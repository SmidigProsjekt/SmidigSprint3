/* Boligvelgeren - shared behaviour

   All project and apartment data comes from the Excel file
   data/<project-id>.xlsx (read by xlsx-reader.js).
   Buyer data (queue position, favourites, submission) comes from
   data/demo-buyer.json in the prototype; in production it would
   come from an API for the logged-in buyer.

   Nothing about a specific project is written in this file or in
   the HTML. To add a new building, add a new Excel file (see README.md). */

/* ---------- Fixed vocabulary (the same for every project) ----------
   Projects refer to these keys, e.g. "sun": "evening". Rank decides
   which apartment is "best" when favourites are compared. */
const SUN = {
  morning: { label: "Morgen",     chip: "Morgensol",      text: "Morgensol",            hour: 8,  rank: 1,
             hours: { sommer: [6, 12], vinter: [9, 12] } },
  evening: { label: "Kveld",      chip: "Kveldssol",      text: "Kveldssol på balkong", hour: 17, rank: 2,
             hours: { sommer: [15, 23], vinter: [13, 16] } },
  allDay:  { label: "Hele dagen", chip: "Sol hele dagen", text: "Sol hele dagen",       hour: 13, rank: 3,
             hours: { sommer: [9, 20], vinter: [10, 15] } }
};
/* hours: when the balcony gets sun, [from, to) in whole hours.
   DAYLIGHT: when the sun is up at all (roughly Oslo). Used by the sun slider on 04. */
const DAYLIGHT = { sommer: [4, 23], vinter: [9, 16] };
const SLIDER_HOURS = { sommer: [6, 22], vinter: [9, 16] };
const VIEW = {
  street:    { label: "Gate", rank: 1 },
  courtyard: { label: "Gård", rank: 2 },
  park:      { label: "Park", rank: 3 }
};

/* What is compared between favourites. "tag" is shown on the
   apartment when it is the best of the favourites on that point. */
const COMPARE = [
  { key: "price", label: "Pris",      better: "low",  tag: "Lavest pris",       value: (a) => a.price,           show: (a) => mill(a.price) },
  { key: "save",  label: "Du sparer", better: "high", tag: "Størst besparelse", value: (a) => a.save,            show: (a) => num(a.save) },
  { key: "area",  label: "Areal",     better: "high", tag: "Størst areal",      value: (a) => a.area,            show: (a) => `${a.area} m²` },
  // No "best" for bedrooms: whether more is better depends on the buyer
  { key: "bedrooms", label: "Soverom", better: null,                            value: (a) => a.bedrooms,        show: (a) => String(a.bedrooms) },
  { key: "floor", label: "Etasje",    better: "high",                           value: (a) => a.floor,           show: (a) => `${a.floor}.` },
  { key: "sun",   label: "Sol",       better: "high", tag: "Mest sol",          value: (a) => SUN[a.sun].rank,   show: (a) => SUN[a.sun].label },
  { key: "view",  label: "Utsikt",    better: "high",                           value: (a) => VIEW[a.view].rank, show: (a) => VIEW[a.view].label },
  // No "best" for garage either: not every buyer has a car
  { key: "garage", label: "Garasjeplass", better: null,                         value: (a) => +a.garage,         show: (a) => (a.garage ? "Ja" : "Nei") }
];

const BUYER_FILE = "data/demo-buyer.json";

/* Formatting helpers */
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const num = (n) => n.toLocaleString("nb-NO");
const kr = (n) => `${num(n)} kr`;
const mill = (n) => `${(n / 1e6).toFixed(2).replace(".", ",")} mill`;
const cap = (s) => s.charAt(0).toUpperCase() + s.slice(1);

const WEEKDAYS = ["søndag", "mandag", "tirsdag", "onsdag", "torsdag", "fredag", "lørdag"];
const MONTHS = ["januar", "februar", "mars", "april", "mai", "juni", "juli", "august", "september", "oktober", "november", "desember"];
const MONTHS_SHORT = ["jan.", "feb.", "mars", "apr.", "mai", "juni", "juli", "aug.", "sept.", "okt.", "nov.", "des."];

/* Parse "2026-12-04", "2026-12-04T12:00" or "2027-01" as local time */
function parseDate(s) {
  const m = /^(\d{4})-(\d{2})(?:-(\d{2}))?(?:T(\d{2}):(\d{2}))?$/.exec(s || "");
  if (!m) return null;
  const d = new Date(+m[1], +m[2] - 1, +(m[3] || 1), +(m[4] || 0), +(m[5] || 0));
  return isNaN(d) ? null : d;
}
const pad = (n) => String(n).padStart(2, "0");
const dm = (d) => `${d.getDate()}.${d.getMonth() + 1}`;                       // 4.12
const dmy = (d) => `${dm(d)}.${d.getFullYear()}`;                               // 4.12.2026
const hhmm = (d) => `${pad(d.getHours())}:${pad(d.getMinutes())}`;              // 09:41
const clock = (d) => d.getMinutes() ? `kl. ${hhmm(d)}` : `kl. ${d.getHours()}`; // kl. 12 / kl. 09:41
const weekday = (d) => WEEKDAYS[d.getDay()];                                    // fredag
const weekdayShort = (d) => cap(weekday(d).slice(0, 3));                        // Fre
const shortDate = (d) => `${d.getDate()}. ${MONTHS_SHORT[d.getMonth()]}`;       // 3. sept.
const monthYear = (d) => `${MONTHS_SHORT[d.getMonth()]} ${d.getFullYear()}`;    // aug. 2028
function dayRange(a, b) {                                                       // 7.–9.12
  const sameMonth = a.getMonth() === b.getMonth() && a.getFullYear() === b.getFullYear();
  return sameMonth ? `${a.getDate()}.–${dm(b)}` : `${dm(a)}–${dm(b)}`;
}

/* Storage (per project, so two projects never mix) */
const store = {
  get(key) { try { return JSON.parse(sessionStorage.getItem(key)); } catch (e) { return null; } },
  set(key, value) { try { sessionStorage.setItem(key, JSON.stringify(value)); } catch (e) { /* storage unavailable */ } }
};

/* Loading and checking the data */
async function loadJSON(path) {
  const res = await fetch(path, { cache: "no-cache" });
  if (!res.ok) throw new Error(`Fant ikke ${path} (${res.status})`);
  try { return await res.json(); }
  catch (e) { throw new Error(`${path} er ikke gyldig JSON: ${e.message}`); }
}

/* Reading the project from Excel: data/<project-id>.xlsx

   The workbook has three sheets. Columns are found by their heading,
   so the owner can reorder columns or add their own (they are ignored).
   Text in parentheses in a heading is ignored: "Pris (kr)" = "Pris". */
const SHEETS = { project: "Prosjekt", apartments: "Leiligheter", nearby: "Nærområdet", comparables: "Sammenlignbare boliger" };

/* Prosjekt sheet: label in column A, value in column B */
const PROJECT_FIELDS = [
  { key: "name",                     label: "Prosjektnavn",                         type: "text",     required: true },
  { key: "city",                     label: "Sted",                                 type: "text",     required: true },
  { key: "unitCount",                label: "Antall leiligheter i bygget",          type: "int" },
  { key: "building.floors",          label: "Etasjer i bygget",                     type: "int",      required: true },
  { key: "building.unitsPerFloor",   label: "Leiligheter per etasje",               type: "int",      required: true },
  { key: "queueSize",                label: "Antall i køen",                        type: "int",      required: true },
  { key: "recommendedChoices.min",   label: "Anbefalt antall favoritter, fra",      type: "int" },
  { key: "recommendedChoices.max",   label: "Anbefalt antall favoritter, til",      type: "int" },
  { key: "brokerFeeRate",            label: "Meglerandel av markedspris",           type: "percent",  required: true },
  { key: "marketPrice.source",       label: "Kilde for markedspris",                type: "text" },
  { key: "marketPrice.updated",      label: "Markedspris oppdatert",                type: "date" },
  { key: "dates.deadline",           label: "Frist for å velge",                    type: "datetime", required: true },
  { key: "dates.offerFrom",          label: "Tilbud sendes fra",                    type: "date",     required: true },
  { key: "dates.offerTo",            label: "Tilbud sendes til",                    type: "date",     required: true },
  { key: "offerReplyDays",           label: "Dager kjøper har til å svare",         type: "int",      required: true },
  { key: "dates.contractBy",         label: "Kontrakt signeres innen",              type: "date",     required: true },
  { key: "dates.constructionStart",  label: "Byggestart",                           type: "month",    required: true },
  { key: "dates.moveIn",             label: "Innflytting",                          type: "month",    required: true },
  { key: "nearbyFuture",             label: "Nytt i nærområdet når bygget er ferdig", type: "text" }
];

const APARTMENT_COLUMNS = [
  { key: "id",          label: "Leilighet",         type: "text",   required: true },
  { key: "floor",       label: "Etasje",            type: "int",    required: true },
  { key: "col",         label: "Plass fra venstre", type: "int",    required: true },
  { key: "area",        label: "Areal",             type: "number", required: true },
  { key: "bedrooms",    label: "Soverom",           type: "int",    required: true },
  { key: "price",       label: "Pris",              type: "money",  required: true },
  { key: "marketPrice", label: "Markedspris",       type: "money",  required: true },
  { key: "sun",         label: "Sol",               type: "choice", options: SUN,  required: true },
  { key: "view",        label: "Utsikt",            type: "choice", options: VIEW, required: true },
  // Optional sun hours. Mistakes here only give a warning; the standard hours for "Sol" are used instead.
  { key: "sunRaw.sommer.0", label: "Sol sommer fra", type: "hour", soft: "Bruker vanlige soltider." },
  { key: "sunRaw.sommer.1", label: "Sol sommer til", type: "hour", soft: "Bruker vanlige soltider." },
  { key: "sunRaw.vinter.0", label: "Sol vinter fra", type: "hour", soft: "Bruker vanlige soltider." },
  { key: "sunRaw.vinter.1", label: "Sol vinter til", type: "hour", soft: "Bruker vanlige soltider." },
  // Optional. Empty -> no garage spot. A mistake only gives a warning.
  { key: "garage",      label: "Garasjeplass",      type: "yesno", soft: "Regnes som Nei." },
  { key: "image",       label: "Bildefil",          type: "image",  required: true },
  { key: "highlights",  label: "Fordeler",          type: "list" }
];

const NEARBY_COLUMNS = [
  { key: "icon",    label: "Ikon",              type: "text" },
  { key: "name",    label: "Sted",              type: "text",    required: true },
  { key: "detail",  label: "Detaljer",          type: "text" },
  { key: "meters",  label: "Avstand",           type: "int",     required: true },
  { key: "minutes", label: "Gangtid",           type: "int",     required: true },
  { key: "map.x",   label: "Kart fra venstre",  type: "mapPct" },
  { key: "map.y",   label: "Kart fra toppen",   type: "mapPct" }
];

/* Sammenlignbare boliger: apartments sold in the area (optional sheet) */
const COMPARABLE_COLUMNS = [
  { key: "name",     label: "Bolig",   type: "text",   required: true },
  { key: "area",     label: "Areal",   type: "number", required: true },
  { key: "price",    label: "Pris",    type: "money",  required: true },
  { key: "bedrooms", label: "Soverom", type: "int" },
  { key: "floor",    label: "Etasje",  type: "int" },
  { key: "built",    label: "Byggeår", type: "int" },
  { key: "sold",     label: "Solgt",   type: "date" },
  { key: "meters",   label: "Avstand", type: "int" }
];

const normLabel = (s) => String(s ?? "").replace(/\(.*?\)/g, "").replace(/\s+/g, " ").trim().toLowerCase();
const isEmpty = (v) => v === null || v === undefined || (typeof v === "string" && v.trim() === "");
function setPath(obj, path, value) {
  const keys = path.split(".");
  let o = obj;
  keys.slice(0, -1).forEach((k) => { o = o[k] ??= {}; });
  o[keys.at(-1)] = value;
}
const isoDate = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

/* Turns one cell into the right kind of value.
   Returns { value } or { error: "what is wrong, in plain Norwegian" } */
function coerce(raw, field, date1904) {
  if (isEmpty(raw)) return { value: null };
  const text = String(raw).trim();
  const toNumber = (s) => Number(String(s).replace(/kr|%/gi, "").replace(/[\s  ]/g, "").replace(",", "."));

  switch (field.type) {
    case "text":
      return { value: text };
    case "int": {
      const n = typeof raw === "number" ? raw : toNumber(text);
      return Number.isInteger(n) && n >= 0 ? { value: n } : { error: `«${text}» må være et helt tall` };
    }
    case "number": {
      const n = typeof raw === "number" ? raw : toNumber(text);
      return Number.isFinite(n) && n > 0 ? { value: n } : { error: `«${text}» må være et tall` };
    }
    case "money": {
      const n = typeof raw === "number" ? raw : Number(text.replace(/kr/gi, "").replace(/[\s  .]/g, "").replace(",", "."));
      return Number.isFinite(n) && n > 0 ? { value: Math.round(n) } : { error: `«${text}» må være et beløp, f.eks. 5 450 000` };
    }
    case "percent": {
      // Excel stores 2,5 % as 0.025. Someone typing just 2,5 means 2,5 %.
      let n = typeof raw === "number" ? raw : toNumber(text);
      if (typeof raw === "string" && text.includes("%")) n = n / 100;
      else if (n >= 1) n = n / 100;
      return Number.isFinite(n) && n >= 0 && n < 1 ? { value: n } : { error: `«${text}» må være en prosent, f.eks. 2,5 %` };
    }
    case "mapPct": {
      let n = typeof raw === "number" ? raw : toNumber(text);
      if (n <= 1 && (typeof raw === "number" || !text.includes("%"))) n = n * 100; // cell formatted as %
      return Number.isFinite(n) && n >= 0 && n <= 100 ? { value: Math.round(n) } : { error: `«${text}» må være mellom 0 og 100 %` };
    }
    case "date": case "datetime": case "month": {
      let d = null;
      if (typeof raw === "number") d = XlsxReader.serialToDate(raw, date1904);
      else {
        let m;
        if ((m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(?:kl\.?\s*)?(\d{1,2})[:.](\d{2}))?$/.exec(text))) d = new Date(+m[3], m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0));
        else if ((m = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/.exec(text))) d = new Date(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
        else if (field.type === "month" && (m = /^(\d{1,2})[.\/-](\d{4})$/.exec(text))) d = new Date(+m[2], m[1] - 1, 1);
        else if (field.type === "month" && (m = /^([a-zæøå]+)\.?\s+(\d{4})$/i.exec(text))) {
          const i = MONTHS.findIndex((name) => name.startsWith(m[1].toLowerCase().slice(0, 3)));
          if (i >= 0) d = new Date(+m[2], i, 1);
        }
      }
      if (!d || isNaN(d)) {
        const example = { date: "07.12.2026", datetime: "04.12.2026 12:00", month: "08.2028 eller august 2028" }[field.type];
        return { error: `«${text}» er ikke en dato. Skriv f.eks. ${example}` };
      }
      if (field.type === "month") return { value: `${d.getFullYear()}-${pad(d.getMonth() + 1)}` };
      if (field.type === "date") return { value: isoDate(d) };
      return { value: `${isoDate(d)}T${pad(d.getHours())}:${pad(d.getMinutes())}`, noTime: d.getHours() === 0 && d.getMinutes() === 0 };
    }
    case "choice": {
      const wanted = normLabel(text);
      const key = Object.keys(field.options).find((k) =>
        [k, field.options[k].label, field.options[k].chip].some((s) => normLabel(s) === wanted));
      const names = Object.values(field.options).map((o) => o.label);
      return key ? { value: key } : { error: `må være ${names.slice(0, -1).join(", ")} eller ${names.at(-1)}, ikke «${text}»` };
    }
    case "hour": {
      // 15, "15", "15:00", "kl. 15", an Excel time (15:00 = 0.625), or "ingen" for no sun
      if (typeof raw === "string" && /^ingen/i.test(text)) return { value: "none" };
      let h = null;
      if (typeof raw === "number") h = raw > 0 && raw < 1 ? Math.round(raw * 24 * 60) / 60 : raw;
      else {
        const m = /^(?:kl\.?\s*)?(\d{1,2})(?:[:.](\d{2}))?$/i.exec(text);
        if (m) h = +m[1] + (m[2] ? +m[2] / 60 : 0);
      }
      return Number.isInteger(h) && h >= 0 && h <= 24
        ? { value: h }
        : { error: `«${text}» må være en hel time fra 0 til 24 (f.eks. 15), eller «ingen»` };
    }
    case "yesno": {
      if (raw === true || raw === false) return { value: raw };
      if (/^(ja|j|yes|y|x|1|true|sant)$/i.test(text)) return { value: true };
      if (/^(nei|n|no|0|false|usant)$/i.test(text)) return { value: false };
      return { error: `må være Ja eller Nei, ikke «${text}»` };
    }
    case "image":
      return { value: text.includes("/") ? text : `img/${text}` };
    case "list":
      return { value: text.split(/[;\n]/).map((s) => s.trim()).filter(Boolean) };
  }
  return { value: raw };
}

/* Reads a sheet that has a heading row; returns rows as objects */
function readTable(book, sheetName, columns, errors, warnings = errors) {
  const rows = book.sheets[sheetName];
  if (!rows) { errors.push(`Fant ikke arket «${sheetName}» i Excel-filen`); return []; }

  const firstLabel = normLabel(columns[0].label);
  const headerIndex = rows.findIndex((r) => r.some((c) => normLabel(c) === firstLabel));
  if (headerIndex < 0) { errors.push(`${sheetName}: fant ikke overskriftsraden (en kolonne som heter «${columns[0].label}»)`); return []; }

  const header = rows[headerIndex].map(normLabel);
  const colOf = new Map();
  for (const col of columns) {
    const i = header.indexOf(normLabel(col.label));
    if (i >= 0) colOf.set(col.key, i);
    else if (col.required) errors.push(`${sheetName}: fant ikke kolonnen «${col.label}»`);
  }
  if (columns.some((c) => c.required && !colOf.has(c.key))) return [];

  const out = [];
  rows.slice(headerIndex + 1).forEach((row, i) => {
    const rowNumber = headerIndex + i + 2;
    if (columns.every((c) => !colOf.has(c.key) || isEmpty(row[colOf.get(c.key)]))) return; // empty row
    const item = {}, problems = [];
    const name = row[colOf.get(columns[0].key)];
    const where = `${sheetName}, rad ${rowNumber}${isEmpty(name) ? "" : ` (${String(name).trim()})`}`;
    for (const col of columns) {
      if (!colOf.has(col.key)) continue;
      const result = coerce(row[colOf.get(col.key)], col, book.date1904);
      const message = `${where}: «${col.label}» ${result.error?.startsWith("«") ? "– " : ""}${result.error}`;
      if (result.error && col.soft) { warnings.push(`${message}. ${col.soft}`); setPath(item, col.key, "invalid"); }
      else if (result.error) problems.push(message);
      else if (result.value === null && col.required) problems.push(`${where}: «${col.label}» er tom`);
      else if (result.value !== null) setPath(item, col.key, result.value);
    }
    out.push({ item, rowNumber, where, problems });
  });
  return out;
}

/* Builds the same project object the pages use, plus lists of errors/warnings */
function projectFromWorkbook(book, id) {
  const errors = [], warnings = [];
  const project = { id, recommendedChoices: { min: 2, max: 3 }, nearby: [] };

  // Prosjekt sheet (label -> value)
  const rows = book.sheets[SHEETS.project];
  if (!rows) errors.push(`Fant ikke arket «${SHEETS.project}» i Excel-filen`);
  else {
    for (const field of PROJECT_FIELDS) {
      const row = rows.find((r) => normLabel(r[0]) === normLabel(field.label));
      if (!row) { if (field.required) errors.push(`${SHEETS.project}: fant ikke raden «${field.label}»`); continue; }
      const result = coerce(row[1], field, book.date1904);
      const where = `${SHEETS.project}, rad ${rows.indexOf(row) + 1}: «${field.label}»`;
      if (result.error) errors.push(`${where} – ${result.error}`);
      else if (result.value === null) { if (field.required) errors.push(`${where} er tom`); }
      else {
        setPath(project, field.key, result.value);
        if (result.noTime) warnings.push(`${where} har ikke klokkeslett. Skriv f.eks. 04.12.2026 12:00`);
      }
    }
  }
  if (errors.length) return { project: null, errors, warnings };

  // Dates in the right order
  const order = ["deadline", "offerFrom", "offerTo", "contractBy", "constructionStart", "moveIn"];
  const labelOf = (k) => PROJECT_FIELDS.find((f) => f.key === `dates.${k}`).label;
  for (let i = 1; i < order.length; i++) {
    if (parseDate(project.dates[order[i]]) < parseDate(project.dates[order[i - 1]])) {
      warnings.push(`${SHEETS.project}: «${labelOf(order[i])}» er før «${labelOf(order[i - 1])}»`);
    }
  }

  // Leiligheter sheet
  const { floors, unitsPerFloor } = project.building;
  const ids = new Map(), cells = new Map();
  project.apartments = [];
  for (const { item: a, rowNumber, where, problems } of readTable(book, SHEETS.apartments, APARTMENT_COLUMNS, errors, warnings)) {
    a.sunHours = sunHoursFrom(a.sunRaw, where, warnings);
    delete a.sunRaw;
    a.garage = a.garage === true;
    if (!problems.length) {
      if (ids.has(a.id)) problems.push(`${where}: samme navn som rad ${ids.get(a.id)}`);
      if (a.floor < 1 || a.floor > floors) problems.push(`${where}: etasje ${a.floor} finnes ikke (bygget har ${floors} etasjer)`);
      if (a.col < 1 || a.col > unitsPerFloor) problems.push(`${where}: plass ${a.col} finnes ikke (${unitsPerFloor} leiligheter per etasje)`);
      const cell = `${a.floor}-${a.col}`;
      if (cells.has(cell)) problems.push(`${where}: har samme etasje og plass som ${cells.get(cell)}`);
    }
    if (problems.length) { errors.push(...problems, `→ ${a.id || `Rad ${rowNumber}`} vises ikke på nettsiden før dette er rettet.`); continue; }
    if (a.price >= a.marketPrice) warnings.push(`${where}: prisen er ikke lavere enn markedsprisen`);
    // Naming scheme A-302 = building A, 3rd floor, apartment 2 from the left
    const name = /^[A-ZÆØÅ]+-(\d+?)(\d{2})$/i.exec(a.id);
    if (name && (+name[1] !== a.floor || +name[2] !== a.col)) {
      warnings.push(`${where}: navnet betyr ${+name[1]}. etasje, leilighet ${+name[2]}, men Etasje er ${a.floor} og Plass fra venstre er ${a.col}`);
    }
    ids.set(a.id, rowNumber);
    cells.set(`${a.floor}-${a.col}`, a.id);
    project.apartments.push(a);
  }
  if (!project.apartments.length && !errors.length) errors.push(`${SHEETS.apartments}: ingen leiligheter er fylt inn`);

  // Nærområdet sheet (optional)
  if (book.sheets[SHEETS.nearby]) {
    for (const { item, problems } of readTable(book, SHEETS.nearby, NEARBY_COLUMNS, warnings)) {
      if (problems.length) { warnings.push(...problems); continue; }
      if (item.map && (item.map.x === undefined || item.map.y === undefined)) delete item.map;
      project.nearby.push(item);
    }
  }

  // Sammenlignbare boliger sheet (optional). Rows with mistakes are skipped with a warning.
  project.comparables = [];
  if (book.sheets[SHEETS.comparables]) {
    for (const { item, problems } of readTable(book, SHEETS.comparables, COMPARABLE_COLUMNS, warnings)) {
      if (problems.length) { warnings.push(...problems, `-> ${item.name || "Raden"} er ikke med i sammenligningen.`); continue; }
      project.comparables.push(item);
    }
  }
  return { project, errors, warnings };
}

/* Sun hours from the four optional columns.
   { sommer: [from, to] } = own hours, { vinter: null } = no sun, missing season = standard hours */
function sunHoursFrom(raw = {}, where, warnings) {
  const hours = {};
  for (const season of ["sommer", "vinter"]) {
    const [from, to] = [raw[season]?.[0], raw[season]?.[1]];
    if (from === undefined && to === undefined) continue;
    if (from === "invalid" || to === "invalid") continue; // already warned about that cell
    if (from === "none" || to === "none") { hours[season] = null; continue; }
    if (from === undefined || to === undefined) {
      warnings.push(`${where}: fyll inn både «Sol ${season} fra» og «Sol ${season} til». Bruker vanlige soltider for ${season}en.`);
      continue;
    }
    if (from >= to) {
      warnings.push(`${where}: «Sol ${season} fra» (${from}) må være før «til» (${to}). Bruker vanlige soltider for ${season}en.`);
      continue;
    }
    hours[season] = [from, to];
  }
  return hours;
}

/* Tell the owner about image files that don't exist */
async function checkImages(project, fileName) {
  const missing = [];
  await Promise.all(project.apartments.map(async (a) => {
    try {
      const res = await fetch(a.image, { method: "HEAD", cache: "no-cache" });
      if (!res.ok) missing.push(`${a.id}: fant ikke bildefilen «${a.image.replace(/^img\//, "")}» i img-mappen`);
    } catch (e) { /* offline: skip */ }
  }));
  if (missing.length) showBanner(`Sjekk ${fileName}`, missing, "warning");
}

function showBanner(title, lines, kind = "error") {
  const box = document.createElement("div");
  box.className = `data-banner data-banner--${kind}`;
  box.setAttribute("role", "alert");
  box.innerHTML = `<strong>${esc(title)}</strong>${lines.length ? `<ul>${lines.map((l) => `<li>${esc(l)}</li>`).join("")}</ul>` : ""}`;
  document.body.prepend(box);
}

/* Derived numbers: stored once in the JSON, calculated here */
function enrich(a, project) {
  const save = a.marketPrice - a.price;
  const broker = Math.round((a.marketPrice * project.brokerFeeRate) / 10000) * 10000;
  return {
    ...a,
    market: a.marketPrice,
    save,
    pct: Math.round((save / a.marketPrice) * 100),
    broker,
    margin: save - broker,
    highlights: a.highlights || []
  };
}

/* Buyer state: favourites and ranking */
const param = (name) => new URLSearchParams(location.search).get(name);

function buyerForProject(ctx) {
  return ctx.buyer.projectId === ctx.project.id ? ctx.buyer : {};
}

function getFavourites(ctx) {
  const saved = store.get(`favoritter:${ctx.project.id}`) ?? []; // the customer starts with no favourites
  return saved.map((id) => ctx.byId.get(id)).filter(Boolean);
}
function setFavourite(ctx, apt, on) {
  const ids = getFavourites(ctx).map((a) => a.id).filter((id) => id !== apt.id);
  if (on) ids.push(apt.id);
  store.set(`favoritter:${ctx.project.id}`, ids);
}
const isFavourite = (ctx, apt) => getFavourites(ctx).includes(apt);

/* Saved ranking, cleaned up against the current favourites */
function getRanking(ctx) {
  const favs = getFavourites(ctx);
  const saved = (store.get(`rangering:${ctx.project.id}`) || []).map((id) => ctx.byId.get(id));
  const order = saved.filter((a) => a && favs.includes(a));
  favs.forEach((a) => { if (!order.includes(a)) order.push(a); });
  return order;
}
const saveRanking = (ctx, ids) => store.set(`rangering:${ctx.project.id}`, ids);

/* Has the customer pressed "Send valget"? Stores when, as "2026-12-14T13:06" */
const getSent = (ctx) => store.get(`sendt:${ctx.project.id}`);
function markSent(ctx) {
  const d = new Date();
  store.set(`sendt:${ctx.project.id}`, { at: `${isoDate(d)}T${pad(d.getHours())}:${pad(d.getMinutes())}` });
}

/* Filters (03 Velg + Dine treff)
   Chosen by the customer in the filter panel and kept for the
   session. Nothing is filtered until the customer chooses to. */
const EMPTY_FILTERS = { priceMode: "total", priceMin: null, priceMax: null, bedrooms: [], areaMin: null, areaMax: null, floors: [], garage: false };

function getFilters(ctx) {
  return { ...EMPTY_FILTERS, ...(store.get(`filtre:${ctx.project.id}`) || {}) };
}
const setFilters = (ctx, f) => store.set(`filtre:${ctx.project.id}`, f);
const pricePerM2 = (a) => Math.round(a.price / a.area);

/* Swaps fra/til if the customer typed them the wrong way round */
function tidyFilters(f) {
  const out = { ...f, bedrooms: [...f.bedrooms], floors: [...f.floors] };
  for (const [lo, hi] of [["priceMin", "priceMax"], ["areaMin", "areaMax"]]) {
    if (out[lo] != null && out[hi] != null && out[lo] > out[hi]) [out[lo], out[hi]] = [out[hi], out[lo]];
  }
  return out;
}

function matchesFilters(a, f) {
  const price = f.priceMode === "perM2" ? pricePerM2(a) : a.price;
  return (f.priceMin == null || price >= f.priceMin) && (f.priceMax == null || price <= f.priceMax)
    && (!f.bedrooms.length || f.bedrooms.includes(a.bedrooms))
    && (f.areaMin == null || a.area >= f.areaMin) && (f.areaMax == null || a.area <= f.areaMax)
    && (!f.floors.length || f.floors.includes(a.floor))
    && (!f.garage || a.garage);
}

/* Apartments that match the customer's filters, in the order of the Excel sheet */
function candidates(ctx, filters = getFilters(ctx)) {
  const f = tidyFilters(filters);
  return ctx.apartments.filter((a) => matchesFilters(a, f));
}

const listText = (items) => items.length < 2 ? items.join("") : `${items.slice(0, -1).join(", ")} og ${items.at(-1)}`;
const millShort = (n) => num(Math.round(n / 1e4) / 100);
function rangeText(min, max, fmt, unit) {
  if (min != null && max != null) return min === max ? `${fmt(min)}${unit}` : `${fmt(min)}–${fmt(max)}${unit}`;
  return max != null ? `Maks ${fmt(max)}${unit}` : `Fra ${fmt(min)}${unit}`;
}

/* Short descriptions of the active filters, for the chips above the results */
function filterChips(filters) {
  const f = tidyFilters(filters);
  const chips = [];
  if (f.priceMin != null || f.priceMax != null) {
    chips.push(f.priceMode === "perM2"
      ? rangeText(f.priceMin, f.priceMax, num, " kr/m²")
      : rangeText(f.priceMin, f.priceMax, millShort, " mill"));
  }
  if (f.bedrooms.length) chips.push(`${listText([...f.bedrooms].sort((a, b) => a - b))} soverom`);
  if (f.areaMin != null || f.areaMax != null) chips.push(rangeText(f.areaMin, f.areaMax, num, " m²"));
  if (f.floors.length) chips.push(`${listText([...f.floors].sort((a, b) => a - b).map((n) => `${n}.`))} etasje`);
  if (f.garage) chips.push("Med garasjeplass");
  return chips;
}

/* "6 000 000", "6 mill", "6" (= 6 mill), "5,45" -> number. "" -> null. Nonsense -> undefined */
function parseAmount(text, kind) {
  const t = String(text).toLowerCase().replace(/kr|m²|m2|\/|mill(ioner)?|[\s  ]/g, "").replace(",", ".");
  if (t === "") return null;
  if (!/^\d+(\.\d+)*$/.test(t)) return undefined;
  // "5.450.000" uses dots as thousand separators; "5.45" is a decimal
  let n = /^\d{1,3}(\.\d{3})+$/.test(t) ? Number(t.replace(/\./g, "")) : Number(t);
  if (kind === "total" && n < 100) n *= 1e6; // typed in millions
  return Math.round(n);
}

function initFilters(ctx, onApply) {
  const bar = document.getElementById("filter-bar");
  if (!bar) return;
  const bedroomOptions = [...new Set(ctx.apartments.map((a) => a.bedrooms))].sort((a, b) => a - b);
  const floorOptions = Array.from({ length: ctx.project.building.floors }, (_, i) => i + 1);
  const garageCount = ctx.apartments.filter((a) => a.garage).length;
  const anyGarage = garageCount > 0; // no garage section if the project has no garage spots
  const span = (fn) => { const v = ctx.apartments.map(fn); return [Math.min(...v), Math.max(...v)]; };

  const overlay = document.createElement("div");
  overlay.className = "overlay";
  overlay.innerHTML = `<div class="sheet filter-sheet" role="dialog" aria-modal="true" aria-labelledby="filter-title"></div>`;
  document.body.appendChild(overlay);
  const sheet = overlay.firstElementChild;
  let draft = null, trigger = null;

  const field = (key, label, unit, placeholder, value) => `
    <label class="field"><span>${label}</span>
      <span class="field__box"><input data-field="${key}" inputmode="decimal" autocomplete="off"
        placeholder="${esc(placeholder)}" value="${value == null ? "" : esc(num(value))}"><span class="field__unit">${unit}</span></span>
    </label>`;
  const optionChips = (name, options, chosen, label) => options.map((o) => `
    <button type="button" class="chip" data-${name}="${o}" aria-pressed="${chosen.includes(o)}">${label(o)}</button>`).join("");

  function renderSheet() {
    const perM2 = draft.priceMode === "perM2";
    const [pLo, pHi] = span(perM2 ? pricePerM2 : (a) => a.price);
    const [aLo, aHi] = span((a) => a.area);
    const priceUnit = perM2 ? "kr/m²" : "kr";
    sheet.innerHTML = `
      <div class="filter-sheet__head">
        <h2 id="filter-title">Filtre</h2>
        <button type="button" class="icon-btn" data-filter-close aria-label="Lukk uten å bruke filtrene">✕</button>
      </div>

      <fieldset class="filter-group">
        <legend>Pris</legend>
        <div class="toggle" role="group" aria-label="Vis pris som">
          <button type="button" data-price-mode="total" aria-pressed="${!perM2}" class="${perM2 ? "" : "is-active"}">Totalpris</button>
          <button type="button" data-price-mode="perM2" aria-pressed="${perM2}" class="${perM2 ? "is-active" : ""}">Pris per m²</button>
        </div>
        <div class="range-fields">
          ${field("priceMin", "Fra", priceUnit, num(pLo), draft.priceMin)}
          ${field("priceMax", "Til", priceUnit, num(pHi), draft.priceMax)}
        </div>
        <p class="filter-hint">Leilighetene koster fra ${num(pLo)} til ${num(pHi)} ${priceUnit}.${perM2 ? "" : " Du kan skrive 5,5 for 5,5 mill."}</p>
      </fieldset>

      <fieldset class="filter-group">
        <legend>Soverom</legend>
        <div class="option-chips">${optionChips("bedrooms", bedroomOptions, draft.bedrooms, (n) => `${n} soverom`)}</div>
      </fieldset>

      <fieldset class="filter-group">
        <legend>Størrelse</legend>
        <div class="range-fields">
          ${field("areaMin", "Fra", "m²", num(aLo), draft.areaMin)}
          ${field("areaMax", "Til", "m²", num(aHi), draft.areaMax)}
        </div>
      </fieldset>

      <fieldset class="filter-group">
        <legend>Etasje</legend>
        <div class="option-chips">${optionChips("floor", floorOptions, draft.floors, (n) => `${n}.`)}</div>
        <p class="filter-hint">Velg én eller flere.</p>
      </fieldset>

      ${anyGarage ? `<fieldset class="filter-group">
        <legend>Garasjeplass</legend>
        <div class="option-chips">
          <button type="button" class="chip" data-garage aria-pressed="${draft.garage}">Må ha garasjeplass</button>
        </div>
        <p class="filter-hint">${garageCount} av ${ctx.apartments.length} leiligheter har garasjeplass.</p>
      </fieldset>` : ""}

      <div class="filter-sheet__foot">
        <button type="button" class="link-btn filter-reset" data-filter-reset>Nullstill</button>
        <button type="button" class="btn btn-primary" data-filter-apply></button>
      </div>`;
    updateCount();
  }

  function updateCount() {
    const n = candidates(ctx, draft).length;
    const btn = sheet.querySelector("[data-filter-apply]");
    btn.textContent = n ? `Vis ${n} ${n === 1 ? "leilighet" : "leiligheter"}` : "Ingen leiligheter passer";
    btn.disabled = !n;
  }

  function open(from) {
    draft = getFilters(ctx);
    trigger = from;
    renderSheet();
    overlay.classList.add("is-open");
    document.body.style.overflow = "hidden";
    sheet.querySelector("[data-price-mode]").focus();
  }
  function close() {
    overlay.classList.remove("is-open");
    document.body.style.overflow = "";
    if (trigger && document.contains(trigger)) trigger.focus();
    else bar.querySelector("[data-filter-open]")?.focus();
  }
  function apply(filters) {
    setFilters(ctx, tidyFilters(filters));
    renderBar();
    onApply();
  }

  function renderBar() {
    const chips = filterChips(getFilters(ctx));
    const count = document.getElementById("filter-count");
    count.textContent = chips.length;
    count.hidden = !chips.length;
    document.getElementById("chips").innerHTML = chips.length
      ? chips.map((c) => `<button type="button" class="chip" data-filter-open aria-label="${esc(c)}. Endre filtre">${esc(c)}</button>`).join("")
        + `<button type="button" class="link-btn filter-clear" data-filter-clear>Fjern filtre</button>`
      : `<span class="filter-none">Viser alle ${ctx.apartments.length} leilighetene</span>`;
  }

  // Panel: choices change the draft; nothing is applied until "Vis …"
  sheet.addEventListener("click", (e) => {
    const t = e.target.closest("button");
    if (!t) return;
    if (t.dataset.priceMode && t.dataset.priceMode !== draft.priceMode) {
      draft.priceMode = t.dataset.priceMode;
      draft.priceMin = draft.priceMax = null; // a total price makes no sense per m²
      renderSheet();
      sheet.querySelector(`[data-price-mode="${draft.priceMode}"]`).focus();
    } else if (t.hasAttribute("data-garage")) {
      draft.garage = !draft.garage;
      t.setAttribute("aria-pressed", String(draft.garage));
      updateCount();
    } else if (t.dataset.bedrooms || t.dataset.floor) {
      const [list, value] = t.dataset.bedrooms ? [draft.bedrooms, +t.dataset.bedrooms] : [draft.floors, +t.dataset.floor];
      const i = list.indexOf(value);
      i >= 0 ? list.splice(i, 1) : list.push(value);
      t.setAttribute("aria-pressed", String(i < 0));
      updateCount();
    } else if (t.hasAttribute("data-filter-reset")) {
      draft = { ...EMPTY_FILTERS, bedrooms: [], floors: [] };
      renderSheet();
      sheet.querySelector("[data-filter-reset]").focus();
    } else if (t.hasAttribute("data-filter-apply")) {
      apply(draft);
      close();
    } else if (t.hasAttribute("data-filter-close")) {
      close();
    }
  });
  sheet.addEventListener("input", (e) => {
    const input = e.target.closest("[data-field]");
    if (!input) return;
    const key = input.dataset.field;
    const value = parseAmount(input.value, key.startsWith("price") && draft.priceMode === "total" ? "total" : "plain");
    input.setAttribute("aria-invalid", String(value === undefined));
    draft[key] = value === undefined ? null : value;
    updateCount();
  });
  sheet.addEventListener("focusout", (e) => {
    const input = e.target.closest("[data-field]");
    if (input && input.getAttribute("aria-invalid") !== "true") {
      const v = draft[input.dataset.field];
      input.value = v == null ? "" : num(v);
    }
  });
  sheet.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && e.target.matches("[data-field]")) {
      e.preventDefault();
      const btn = sheet.querySelector("[data-filter-apply]");
      if (!btn.disabled) btn.click();
    }
  });
  overlay.addEventListener("click", (e) => { if (e.target === overlay) close(); });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && overlay.classList.contains("is-open")) close();
  });

  // Page: open the panel, or clear all filters
  document.addEventListener("click", (e) => {
    const opener = e.target.closest("[data-filter-open]");
    if (opener) { open(opener); return; }
    if (e.target.closest("[data-filter-clear]")) {
      apply(EMPTY_FILTERS);
      bar.querySelector("[data-filter-open]").focus();
    }
  });

  renderBar();
}

/* "Se favoritter" is greyed out until there is at least one favourite */
function updateFavButtons(ctx) {
  const n = getFavourites(ctx).length;
  document.querySelectorAll("[data-fav-link]").forEach((a) => {
    a.textContent = n ? `Se favoritter (${n})` : "Se favoritter (ingen favoritter)";
    a.classList.toggle("is-disabled", !n);
    if (n) {
      a.href = "sammenlign.html";
      a.removeAttribute("aria-disabled");
      a.removeAttribute("role");
    } else {
      a.removeAttribute("href");
      a.setAttribute("aria-disabled", "true");
      a.setAttribute("role", "link");
    }
  });
}

/* "Best of your favourites" – calculated, never stored */
function bestKeys(apt, pool) {
  if (pool.length < 2) return [];
  return COMPARE.filter((rule) => {
    if (!rule.better) return false;
    const values = pool.map(rule.value);
    const top = rule.better === "low" ? Math.min(...values) : Math.max(...values);
    if (values.every((v) => v === top)) return false; // a tie on everything is not "best"
    return rule.value(apt) === top;
  }).map((rule) => rule.key);
}
/* Compare an apartment with the favourites (plus itself, if it isn't one) */
function poolFor(ctx, apt) {
  const favs = getFavourites(ctx);
  return favs.includes(apt) ? favs : [...favs, apt];
}
function tagsFor(ctx, apt) {
  const best = bestKeys(apt, poolFor(ctx, apt));
  return [...COMPARE.filter((r) => r.tag && best.includes(r.key)).map((r) => r.tag), ...apt.highlights, ...(apt.garage ? ["Garasjeplass"] : [])];
}
const tagsHTML = (tags) => tags.map((t) => `<li>${esc(t)}</li>`).join("");

function detailItems(ctx, apt) {
  const best = bestKeys(apt, poolFor(ctx, apt));
  return ["area", "floor", "sun", "view"].map((key) => {
    const rule = COMPARE.find((r) => r.key === key);
    return `<div class="detail${best.includes(key) ? " is-best" : ""}"><dt>${rule.label}</dt><dd>${esc(rule.show(apt))}</dd></div>`;
  }).join("");
}

function miniBuilding(ctx, apt) {
  let cells = "";
  for (let floor = ctx.project.building.floors; floor >= 1; floor--) {
    for (let col = 1; col <= ctx.project.building.unitsPerFloor; col++) {
      const on = floor === apt.floor && col === apt.col;
      cells += `<span class="mini-building__unit${on ? " is-on" : ""}"></span>`;
    }
  }
  return cells;
}

function setText(id, text) {
  const el = document.getElementById(id);
  if (el) el.textContent = text;
}
function setHTML(id, html) {
  const el = document.getElementById(id);
  if (el) el.innerHTML = html;
}

/* Text that appears on many pages: <span data-bind="..."> */
function bindings(ctx) {
  const { project: p } = ctx;
  const b = buyerForProject(ctx);
  const deadline = parseDate(p.dates.deadline);
  const choices = p.recommendedChoices || {};
  const total = ctx.apartments.reduce((sum, a) => sum + a.save, 0);
  const marketTotal = ctx.apartments.reduce((sum, a) => sum + a.market, 0);
  const invited = parseDate(b.invitedAt);
  const registered = parseDate(b.registeredAt);

  return {
    projectName: p.name,
    projectEyebrow: `${p.name} · ${p.city}`,
    unitCount: String(p.unitCount ?? ctx.apartments.length),
    moveInYear: String(parseDate(p.dates.moveIn).getFullYear()),
    deadlineShort: `${weekdayShort(deadline)} ${dm(deadline)}`,
    deadlineClock: clock(deadline),
    deadlineDayTime: `${weekday(deadline)} ${clock(deadline)}`,
    deadlineFull: `${weekday(deadline)} ${dm(deadline)} ${clock(deadline)}`,
    contractBy: dm(parseDate(p.dates.contractBy)),
    queueNumber: String(b.queuePosition ?? "–"),
    queueSize: String(p.queueSize),
    queuePosition: `Nr. ${b.queuePosition ?? "–"} av ${p.queueSize}`,
    queueSince: registered ? `${shortDate(registered)} ${registered.getFullYear()}` : "",
    registeredShort: registered ? shortDate(registered) : "",
    savingsAvg: marketTotal ? `${Math.round((total / marketTotal) * 100)} %` : "",
    firstName: b.firstName || "",
    recommendedChoices: choices.min && choices.max && choices.min !== choices.max
      ? `${choices.min}–${choices.max}` : String(choices.max || choices.min || 3),
    inviteTime: invited ? hhmm(invited) : "",
    inviteDateLong: invited ? `${weekday(invited)} ${invited.getDate()}. ${MONTHS[invited.getMonth()]} ${clock(invited)}` : ""
  };
}
function applyBindings(ctx) {
  const values = bindings(ctx);
  document.querySelectorAll("[data-bind]").forEach((el) => {
    el.textContent = values[el.dataset.bind] ?? "";
  });
  // Keep links inside the flow on the same project
  document.querySelectorAll("[data-project-link]").forEach((a) => {
    const url = new URL(a.getAttribute("href"), location.href);
    url.searchParams.set("project", ctx.project.id);
    a.href = url.pathname.split("/").pop() + url.search;
  });
}

/* Pages */
const pages = {};

/* Stepper (Velg -> Sammenlign -> Ranger -> Send)
   Every step is a link. Sammenlign and Ranger need at least one favourite,
   and Send (the receipt) needs the choice to have been sent. If not, a short
   message under the steps says what to do instead of opening an empty page. */
function initStepper(ctx) {
  const stepper = document.querySelector(".stepper");
  if (!stepper) return;
  const page = document.body.dataset.page;

  const note = document.createElement("div");
  note.className = "stepper-note";
  note.setAttribute("role", "status");
  note.hidden = true;
  stepper.after(note);

  const show = (title, text, action) => {
    note.innerHTML = `
      <button type="button" class="stepper-note__close" aria-label="Lukk">✕</button>
      <strong>${title}</strong>
      <p>${text}</p>
      ${action}`;
    note.hidden = false;
    note.querySelector(".stepper-note__action")?.focus();
  };
  const hide = () => { note.hidden = true; };
  // On the page the button would lead to, "Skjønner" just closes the message
  const goTo = (href, label, here) => here
    ? `<button type="button" class="btn btn-primary stepper-note__action" data-note-close>Skjønner</button>`
    : `<a class="btn btn-primary stepper-note__action" href="${href}">${label}</a>`;

  stepper.addEventListener("click", (e) => {
    const link = e.target.closest("a[data-step]");
    if (!link) return;
    const step = link.dataset.step;
    const favs = getFavourites(ctx).length;

    if ((step === "sammenlign" || step === "ranger" || step === "send") && !favs) {
      e.preventDefault();
      show("Du har ingen favoritter ennå",
        "Trykk ❤ på leilighetene du liker. Da kan du sammenligne, rangere og sende dem.",
        goTo("velg.html", "Velg leiligheter", page === "velg"));
    } else if (step === "send" && !getSent(ctx)) {
      e.preventDefault();
      show("Du har ikke sendt valget ennå",
        "Ranger favorittene dine og trykk «Send valget».",
        goTo("ranger.html", "Gå til Ranger", page === "ranger"));
    } else {
      hide();
    }
  });

  note.addEventListener("click", (e) => {
    if (e.target.closest(".stepper-note__close, [data-note-close]")) {
      hide();
      // On Ranger, point to the button the message talks about
      const target = page === "ranger" && document.querySelector("[data-send]:not(.is-disabled)");
      (target || stepper.querySelector("a[aria-current]"))?.focus();
    }
  });
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && !note.hidden) hide(); });
  document.addEventListener("click", (e) => {
    if (!note.hidden && !note.contains(e.target) && !stepper.contains(e.target)) hide();
  });
}

/* 00 - E-post */
pages.mail = (ctx) => {
  document.title = `Innboks · Nå er det din tur, ${buyerForProject(ctx).firstName || ""}!`;
};

/* 02 - Start */
pages.start = (ctx) => {
  ctx.current = candidates(ctx)[0] || ctx.apartments[0];
};

/* 03 - Velg (one apartment at a time) */
pages.velg = (ctx) => {
  const layout = document.getElementById("match-layout");
  const empty = document.getElementById("no-match");
  let list = [], apt = null;

  const render = () => {
    ctx.current = apt;
    setText("apt-id", `${apt.id} · ${apt.floor}. etasje`);
    setText("apt-price", kr(apt.price));
    setText("apt-meta", `${apt.area} m² · ${apt.bedrooms} soverom · ${kr(pricePerM2(apt))}/m²`);
    setText("apt-save", `${kr(apt.save)} · ${apt.pct} %`);
    setText("apt-market", kr(apt.market));
    setText("apt-counter", `Leilighet ${list.indexOf(apt) + 1} av ${list.length}`);
    setHTML("apt-details", detailItems(ctx, apt));
    setHTML("apt-tags", tagsHTML(tagsFor(ctx, apt)));
    document.getElementById("apt-photo").style.backgroundImage = `url("${apt.image}")`;
    setHTML("apt-mini", miniBuilding(ctx, apt));
    document.getElementById("apt-mini").style.gridTemplateColumns = `repeat(${ctx.project.building.unitsPerFloor}, 18px)`;
    setText("apt-mini-label", `${apt.id} · ${apt.floor}. etasje`);
    document.querySelectorAll("[data-detail-link]").forEach((link) => {
      link.href = `leilighet.html?id=${encodeURIComponent(apt.id)}`;
    });
    const like = document.querySelector("[data-like]");
    const fav = isFavourite(ctx, apt);
    like.setAttribute("aria-pressed", String(fav));
    like.setAttribute("aria-label", fav ? `${apt.id} er i favorittene. Gå til neste` : `Legg ${apt.id} til favoritter og gå til neste`);
    document.querySelector("[data-skip]").setAttribute("aria-label", `Ikke interessert i ${apt.id}. Gå til neste`);
    updateFavButtons(ctx);
  };

  const refresh = (preferId) => {
    list = candidates(ctx);
    layout.hidden = !list.length;
    empty.hidden = !!list.length;
    updateFavButtons(ctx);
    if (!list.length) { apt = ctx.current = null; return; }
    apt = list.find((a) => a.id === preferId) || list[0];
    render();
  };

  const next = () => { apt = list[(list.indexOf(apt) + 1) % list.length]; render(); };
  document.querySelector("[data-like]").addEventListener("click", () => { if (apt) { setFavourite(ctx, apt, true); next(); } });
  document.querySelector("[data-skip]").addEventListener("click", () => { if (apt) { setFavourite(ctx, apt, false); next(); } });

  initFilters(ctx, () => refresh(apt?.id));
  refresh(param("id"));
};

/* Sketch - Dine treff */
pages.treff = (ctx) => {
  const results = document.getElementById("results");
  const empty = document.getElementById("no-match");

  const render = () => {
    const [first, ...rest] = candidates(ctx);
    results.hidden = !first;
    empty.hidden = !!first;
    updateFavButtons(ctx);
    ctx.current = first || null;
    if (!first) return;
    setText("result-count", `${rest.length + 1} ${rest.length ? "leiligheter" : "leilighet"}`);
    setHTML("result-feature", `
      <a class="result-feature__img photo" href="leilighet.html?id=${esc(first.id)}" aria-label="Se ${esc(first.id)}"
         style="display:block; background-image:url('${esc(first.image)}')"></a>
      <div class="apt-card">
        <p class="apt-card__id">${esc(first.id)} · ${first.floor}. etasje</p>
        <h2 class="apt-card__price">${kr(first.price)}</h2>
        <p class="apt-card__meta">${first.area} m² · ${first.bedrooms} soverom · ${esc(SUN[first.sun].text)}</p>
        <div class="save-box">
          <div>
            <p class="save-box__label">Du sparer</p>
            <p class="save-box__value">${kr(first.save)} · ${first.pct} %</p>
          </div>
          <p class="save-box__market">Markedspris ca.<br>${kr(first.market)}</p>
        </div>
        <button class="link-btn link-arrow" type="button" data-open="regn">Hvorfor billigere? Slik regner vi →</button>
      </div>`);
    setHTML("result-others", rest.map((a) => `
      <a class="result-small" href="leilighet.html?id=${esc(a.id)}">
        <div class="result-small__img photo" style="background-image:url('${esc(a.image)}')"></div>
        <div>
          <p class="apt-card__id">${esc(a.id)} · ${a.floor}. etasje · ${a.area} m²</p>
          <p class="result-small__price">${kr(a.price)}</p>
          <span class="pill-save">Du sparer ${kr(a.save)}</span>
        </div>
      </a>`).join("") +
      `<a class="btn btn-primary btn-block" href="leilighet.html?id=${esc(first.id)}">Se ${esc(first.id)}</a>`);
  };

  initFilters(ctx, render);
  render();
};

/* 04 - Leilighet */
pages.leilighet = (ctx) => {
  const apt = ctx.byId.get(param("id")) || candidates(ctx)[0] || ctx.apartments[0];
  ctx.current = apt;
  const { floors, unitsPerFloor } = ctx.project.building;

  document.title = `${ctx.project.name} · ${apt.id}`;
  setText("d-title", `${apt.id} · ${apt.floor}. etasje`);
  setText("d-market", kr(apt.market));
  setText("d-price", kr(apt.price));
  setText("d-save", `${kr(apt.save)} · ${apt.pct} %`);
  setText("d-broker", kr(apt.broker));
  setText("d-margin", kr(apt.margin));
  setHTML("d-details", `<div class="detail"><dt>Soverom</dt><dd>${apt.bedrooms}</dd></div>` + detailItems(ctx, apt)
    + `<div class="detail"><dt>Garasjeplass</dt><dd>${apt.garage ? "Ja" : "Nei"}</dd></div>`);
  setHTML("d-tags", tagsHTML(tagsFor(ctx, apt)));
  document.getElementById("d-back").href = `velg.html?id=${encodeURIComponent(apt.id)}`;
  const photo = document.getElementById("d-photo");
  photo.src = apt.image;
  photo.alt = `Illustrasjon av stuen i ${apt.id}`;

  // Other favourites
  const others = getFavourites(ctx).filter((a) => a !== apt);
  document.getElementById("d-others-card").hidden = !others.length;
  setHTML("d-others", others.map((a) => `
    <a class="other-apt" href="leilighet.html?id=${esc(a.id)}">
      <strong>${esc(a.id)}</strong><span>${kr(a.price)} · ${esc(SUN[a.sun].text.toLowerCase())}</span></a>`).join(""));

  // Floor plan, built from the project's floors × units per floor
  const grid = document.getElementById("floorplan");
  grid.style.gridTemplateColumns = `24px repeat(${unitsPerFloor}, 1fr)`;
  const favs = getFavourites(ctx);
  let cells = "";
  for (let floor = floors; floor >= 1; floor--) {
    cells += `<span class="floorplan__label">${floor}.</span>`;
    for (let col = 1; col <= unitsPerFloor; col++) {
      const a = ctx.apartments.find((x) => x.floor === floor && x.col === col);
      const fav = a && (favs.includes(a) || a === apt);
      const selected = a === apt;
      cells += fav
        ? `<button class="unit is-fav${selected ? " is-selected" : ""}" type="button" data-id="${esc(a.id)}"
             aria-pressed="${selected}" aria-label="${esc(a.id)}, ${floor}. etasje">${esc(a.id)}</button>`
        : `<button class="unit" type="button" aria-pressed="false" aria-label="Leilighet i ${floor}. etasje"></button>`;
    }
  }
  grid.innerHTML = cells;
  grid.addEventListener("click", (e) => {
    const unit = e.target.closest(".unit[data-id]");
    if (unit && unit.dataset.id !== apt.id) location.href = `leilighet.html?id=${encodeURIComponent(unit.dataset.id)}`;
  });

  // Nearby: the first four places in the project's list
  setHTML("d-nearby", placesHTML(ctx.project.nearby.slice(0, 4), false));

  // Compare with sold apartments in the area (only if the Excel sheet has some)
  const areaBtn = document.getElementById("d-area-btn");
  if (areaBtn) areaBtn.hidden = !ctx.project.comparables.length;

  // Add to comparison = make it a favourite
  document.getElementById("d-compare").addEventListener("click", () => setFavourite(ctx, apt, true));

  initSun(apt);
};

function placesHTML(places, withDetail) {
  return (places || []).map((p) => `
    <li><span class="places__icon">${esc(p.icon)}</span>
      <span>${esc(p.name)}<small>${withDetail && p.detail ? `${esc(p.detail)} · ` : ""}${p.meters} m</small></span>
      <span class="places__time">${p.minutes} min</span></li>`).join("");
}

/* Sketch - Nærområdet */
pages.naeromrade = (ctx) => {
  const places = [...(ctx.project.nearby || [])].sort((a, b) => a.minutes - b.minutes);
  setHTML("nearby-list", placesHTML(places, true));
  const map = document.getElementById("map");
  map.insertAdjacentHTML("beforeend", places.filter((p) => p.map).map((p) =>
    `<span class="map__pin" style="left:${+p.map.x}%; top:${+p.map.y}%">${esc(p.icon)} ${p.minutes} min</span>`).join(""));
  const future = document.getElementById("nearby-future");
  future.hidden = !ctx.project.nearbyFuture;
  setText("nearby-future-text", ctx.project.nearbyFuture || "");
};

/* Remove a favourite; returns a function that puts it back (for "Angre") */
function removeFavourite(ctx, apt) {
  const favIds = getFavourites(ctx).map((a) => a.id);
  const rankIds = getRanking(ctx).map((a) => a.id);
  setFavourite(ctx, apt, false);
  saveRanking(ctx, rankIds.filter((id) => id !== apt.id));
  return () => {
    store.set(`favoritter:${ctx.project.id}`, favIds);
    saveRanking(ctx, rankIds);
  };
}

/* Short message at the bottom of the screen with an "Angre" button */
let undoTimer = null;
function showUndo(message, onUndo) {
  let toast = document.getElementById("undo-toast");
  if (!toast) {
    toast = document.createElement("div");
    toast.id = "undo-toast";
    toast.className = "undo-toast";
    toast.setAttribute("role", "status");
    toast.innerHTML = `<span></span><button type="button" class="undo-toast__btn">Angre</button>`;
    document.body.appendChild(toast);
  }
  toast.querySelector("span").textContent = message;
  const btn = toast.querySelector("button");
  btn.onclick = () => { hide(); onUndo(); };
  toast.hidden = false;
  toast.classList.add("is-visible");
  function hide() { toast.classList.remove("is-visible"); toast.hidden = true; }
  clearTimeout(undoTimer);
  undoTimer = setTimeout(hide, 8000);
}

/* 06 - Sammenlign */
pages.sammenlign = (ctx) => {
  const wrap = document.getElementById("compare-wrap");
  const empty = document.getElementById("compare-empty");
  const scroller = document.getElementById("compare-scroll");
  const frame = scroller.parentElement;

  // Shows the scroll hint and edge fades only when the table is wider than the page
  const updateScroll = () => {
    const scrollable = scroller.scrollWidth > scroller.clientWidth + 1;
    frame.classList.toggle("is-scrollable", scrollable);
    frame.classList.toggle("at-start", scroller.scrollLeft <= 1);
    frame.classList.toggle("at-end", scroller.scrollLeft + scroller.clientWidth >= scroller.scrollWidth - 1);
    document.getElementById("compare-hint").hidden = !scrollable;
    scroller.tabIndex = scrollable ? 0 : -1; // keyboard users can scroll it with the arrow keys
  };
  scroller.addEventListener("scroll", updateScroll, { passive: true });
  window.addEventListener("resize", updateScroll);

  const render = (focusIndex = null) => {
    const favs = [...getFavourites(ctx)].sort((a, b) => a.id.localeCompare(b.id, "nb"));
    wrap.hidden = !favs.length;
    empty.hidden = !!favs.length;
    setText("compare-sub", favs.length ? `${favs.length} ${favs.length === 1 ? "favoritt" : "favoritter"}` : "");
    if (!favs.length) { empty.querySelector("a").focus(); return; }

    const best = new Map(favs.map((a) => [a, bestKeys(a, favs)]));
    setHTML("compare-head", `<tr><td></td>${favs.map((a) => `
      <th scope="col">
        <div class="compare-col-head">
          <a href="leilighet.html?id=${esc(a.id)}">${esc(a.id)}</a>
          <button type="button" class="remove-btn" data-remove="${esc(a.id)}" aria-label="Fjern ${esc(a.id)} fra favoritter">✕</button>
        </div>
      </th>`).join("")}</tr>`);
    setHTML("compare-body", COMPARE.map((rule) => `
      <tr><th scope="row">${rule.label}</th>${favs.map((a) =>
        `<td${best.get(a).includes(rule.key) ? ' class="best"' : ""}>${esc(rule.show(a))}</td>`).join("")}</tr>`).join(""));
    updateScroll();

    if (focusIndex !== null) {
      const buttons = document.querySelectorAll("#compare-head .remove-btn");
      (buttons[Math.min(focusIndex, buttons.length - 1)] || scroller).focus();
    }
  };

  document.getElementById("compare-head").addEventListener("click", (e) => {
    const btn = e.target.closest("[data-remove]");
    if (!btn) return;
    const apt = ctx.byId.get(btn.dataset.remove);
    const index = [...document.querySelectorAll("#compare-head .remove-btn")].indexOf(btn);
    const restore = removeFavourite(ctx, apt);
    render(index);
    showUndo(`${apt.id} er fjernet fra favorittene.`, () => { restore(); render(index); });
  });

  render();
};

/* 07 - Ranger
   The three at the top are the choice that is sent (inside the box).
   The rest stay below, greyed out, until they are moved up into the box. */
const CHOICES = 3;

pages.ranger = (ctx) => {
  const topList = document.getElementById("rank-list");
  const restList = document.getElementById("rank-rest-list");
  const box = document.getElementById("rank-box");
  const rest = document.getElementById("rank-rest");
  const empty = document.getElementById("rank-empty");
  const ahead = buyerForProject(ctx).aheadWithSameFirstChoice || {};

  document.querySelectorAll("[data-send]").forEach((a) => {
    a.addEventListener("click", () => { if (getFavourites(ctx).length) markSent(ctx); });
  });

  const updateSend = (n) => {
    document.querySelectorAll("[data-send]").forEach((a) => {
      a.classList.toggle("is-disabled", !n);
      if (n) { a.href = "kvittering.html"; a.removeAttribute("aria-disabled"); a.removeAttribute("role"); }
      else { a.removeAttribute("href"); a.setAttribute("aria-disabled", "true"); a.setAttribute("role", "link"); }
    });
  };

  const item = (a, i, total) => {
    const inBox = i < CHOICES;
    const n = ahead[a.id];
    const aheadLine = n === undefined ? ""
      : n === 0 ? `<span class="ahead ahead--none">Ingen foran deg har denne øverst</span>`
      : `<span class="ahead">${n} foran deg har denne øverst</span>`;
    return `
      <li class="rank-item${inBox ? "" : " is-out"}" data-id="${esc(a.id)}">
        <span class="rank-item__num">${inBox ? i + 1 : ""}</span>
        <div>
          <h3>${esc(a.id)}${inBox ? "" : `<span class="visually-hidden"> (ikke med i valget)</span>`}</h3>
          <p>${mill(a.price)} · sparer ${num(a.save)}</p>
          ${aheadLine}
        </div>
        <div class="rank-item__moves">
          <button type="button" data-move="up" aria-label="${i === CHOICES ? `Flytt ${esc(a.id)} opp i valget` : `Flytt ${esc(a.id)} opp`}"${i === 0 ? " disabled" : ""}>↑</button>
          <button type="button" data-move="down" aria-label="${i === CHOICES - 1 && total > CHOICES ? `Flytt ${esc(a.id)} ut av valget` : `Flytt ${esc(a.id)} ned`}"${i === total - 1 ? " disabled" : ""}>↓</button>
          <button type="button" class="rank-item__remove" data-remove aria-label="Fjern ${esc(a.id)} fra favoritter">✕</button>
        </div>
      </li>`;
  };

  // focus: { id, button } to put focus back on the same apartment after redrawing
  const render = (focus = null) => {
    const order = getRanking(ctx);
    const top = order.slice(0, CHOICES);
    const others = order.slice(CHOICES);
    saveRanking(ctx, order.map((a) => a.id));

    box.hidden = !order.length;
    rest.hidden = !others.length;
    empty.hidden = !!order.length;
    updateSend(order.length);
    setText("rank-box-count", `${top.length} av ${CHOICES}`);

    // Empty places in the box when there are fewer than three favourites
    const slots = Array.from({ length: CHOICES - top.length }, (_, k) => `
      <li class="rank-slot" aria-label="Tom plass ${top.length + k + 1}">
        <span class="rank-item__num">${top.length + k + 1}</span>
        <span>Tom plass. <a class="link-arrow" href="velg.html">Legg til flere favoritter →</a></span>
      </li>`).join("");
    topList.innerHTML = top.map((a, i) => item(a, i, order.length)).join("") + (order.length ? slots : "");
    restList.innerHTML = others.map((a, i) => item(a, i + CHOICES, order.length)).join("");

    const missing = document.getElementById("rank-missing");
    missing.hidden = !order.length || top.length >= CHOICES;
    missing.textContent = `Du har ${top.length === 1 ? "bare én favoritt" : `bare ${top.length} favoritter`}. Du kan sende nå, men med tre valg er sjansen større for å få en leilighet du vil ha.`;

    if (!focus) return;
    if (!order.length) { empty.querySelector("a").focus(); return; }
    const li = document.querySelector(`.rank-item[data-id="${CSS.escape(focus.id || "")}"]`);
    const btn = li && (li.querySelector(`[data-move="${focus.button}"]:not(:disabled)`) || li.querySelector("[data-move]:not(:disabled)"));
    if (btn) { btn.focus(); return; }
    // After removing: the remove button now in the same place, else the last one
    const removes = document.querySelectorAll(".rank-item [data-remove]");
    removes[Math.min(focus.index ?? 0, removes.length - 1)]?.focus();
  };

  const say = (text) => { document.getElementById("rank-status").textContent = text; };

  document.querySelector("main").addEventListener("click", (e) => {
    const btn = e.target.closest(".rank-item [data-move], .rank-item [data-remove]");
    if (!btn) return;
    const id = btn.closest(".rank-item").dataset.id;
    const ids = getRanking(ctx).map((a) => a.id);
    const i = ids.indexOf(id);

    if (btn.hasAttribute("data-remove")) {
      const apt = ctx.byId.get(id);
      const restore = removeFavourite(ctx, apt);
      render({ index: i });
      showUndo(`${apt.id} er fjernet fra favorittene.`, () => { restore(); render({ id: apt.id, button: "up" }); });
      return;
    }

    const j = btn.dataset.move === "up" ? i - 1 : i + 1;
    if (j < 0 || j >= ids.length) return;
    [ids[i], ids[j]] = [ids[j], ids[i]];
    saveRanking(ctx, ids);
    render({ id, button: btn.dataset.move });

    // Tell screen readers when something moves in or out of the box
    if (i === CHOICES && j === CHOICES - 1) say(`${id} er nå med i valget. ${ids[CHOICES]} er flyttet ut.`);
    else if (i === CHOICES - 1 && j === CHOICES) say(`${id} er flyttet ut av valget. ${ids[CHOICES - 1]} er nå med.`);
    else say(`${id} er nå nummer ${j + 1}.`);
  });

  render();
};

/* 09 - Kvittering */
pages.kvittering = (ctx) => {
  const sub = buyerForProject(ctx).submission || {};
  const at = parseDate(getSent(ctx)?.at) || parseDate(sub.submittedAt) || new Date();
  setText("receipt-time", `${dmy(at)} ${clock(at)}`);
  setText("receipt-ref", sub.reference || "–");
  // Only the three in the box on Ranger are sent
  setText("ditt-valg", getRanking(ctx).slice(0, CHOICES).map((a, i) => `${i + 1}. ${a.id}`).join(" · ") || "–");

  const d = ctx.project.dates;
  const deadline = parseDate(d.deadline);
  const days = ctx.project.offerReplyDays;
  const steps = [
    { cls: "is-done", title: "Valget er sendt", when: "I dag", text: "Du kan endre valget frem til fristen." },
    { cls: "is-next", title: "Fordeling", when: `${weekdayShort(deadline)} ${dm(deadline)} ${clock(deadline)}`,
      text: "Boligene fordeles etter køplass. Du får svar på SMS og e-post samme dag." },
    { title: "Tilbud", when: dayRange(parseDate(d.offerFrom), parseDate(d.offerTo)),
      text: `Du får tilbud på én leilighet og har ${days} ${days === 1 ? "dag" : "dager"} på å svare.` },
    { cls: "is-next is-highlight", title: "Kontrakt med BankID", when: `Innen ${dm(parseDate(d.contractBy))}`,
      text: "Du signerer digitalt med BankID her i Boligvelgeren.", link: ["signering.html", "Slik signerer du →"] },
    { title: "Byggeperiode", when: `${cap(monthYear(parseDate(d.constructionStart)))}–${monthYear(parseDate(d.moveIn))}`,
      text: "Du får jevnlige oppdateringer om byggingen." },
    { title: "Innflytting", when: cap(monthYear(parseDate(d.moveIn))),
      text: "Overtakelse og nøkler. Nøyaktig dato kommer i kontrakten." }
  ];
  setHTML("timeline", steps.map((s) => `
    <li${s.cls ? ` class="${s.cls}"` : ""}><span class="timeline__dot"></span>
      <div class="timeline__head"><h3>${s.title}</h3><span>${esc(s.when)}</span></div>
      <p>${esc(s.text)}</p>
      ${s.link ? `<a class="link-arrow" href="${s.link[0]}">${s.link[1]}</a>` : ""}</li>`).join(""));
};

/* Overlays 05 (Slik regner vi) and 08 (Slik fordeles boligene) */
function regnContent(ctx, apt) {
  const perM2 = Math.round(apt.market / apt.area / 10) * 10;
  const updated = parseDate(ctx.project.marketPrice?.updated);
  return `
    <h2 id="overlay-title">Slik regner vi</h2>
    <p class="sheet__lead">Slik kommer vi frem til at du sparer ${kr(apt.save)} på ${esc(apt.id)}.</p>
    <ol class="steps">
      <li><span class="steps__num">1</span><div>
        <h3>Markedspris for ${esc(apt.id)}</h3>
        <p>Snittprisen for nye leiligheter i området, med lignende etasje og standard, er ${kr(perM2)} per m².</p>
        <p class="calc">${kr(perM2)} × ${apt.area} m² ≈ ${kr(apt.market)}</p></div></li>
      <li><span class="steps__num">2</span><div>
        <h3>Din pris</h3>
        <p>Du kjøper til byggepris: ingen megler og ingen utbyggermargin.</p>
        <p class="calc">${kr(apt.price)}</p></div></li>
      <li><span class="steps__num">3</span><div>
        <h3>Du sparer</h3>
        <p class="calc calc--green">${kr(apt.market)} − ${kr(apt.price)} = ${kr(apt.save)} (${apt.pct} %)</p>
        <div class="breakdown">
          <p class="breakdown__title">Besparelsen består av</p>
          <div class="breakdown__row"><span>Ingen megler</span><strong>${kr(apt.broker)}</strong></div>
          <div class="breakdown__row"><span>Ingen utbyggermargin</span><strong>${kr(apt.margin)}</strong></div>
        </div></div></li>
    </ol>
    <div class="note note--warm">
      <strong>Kilde</strong>
      <p>${esc(ctx.project.marketPrice?.source || "")}${updated ? ` Oppdatert ${dmy(updated)}.` : ""} Markedsprisen er et anslag, ikke en takst.</p>
      <p><small>Fiktive tall i prototypen.</small></p>
    </div>
    <button class="btn btn-primary btn-block" type="button" data-close>Skjønner</button>`;
}

/* Overlay - Sammenlign med boliger i området
   The apartment next to the area average, or next to one sold apartment.
   Starts with the sold apartment that is most like this one. */
function areaAverage(list) {
  const sum = (key) => list.reduce((s, c) => s + c[key], 0);
  const span = (values, fmt) => {
    const v = values.filter((x) => x != null);
    if (!v.length) return "–";
    const [lo, hi] = [Math.min(...v), Math.max(...v)];
    return lo === hi ? fmt(lo) : `${fmt(lo)}–${fmt(hi)}`;
  };
  const sold = list.map((c) => parseDate(c.sold)).filter(Boolean).sort((a, b) => a - b);
  return {
    name: `Snitt i området (${list.length} ${list.length === 1 ? "bolig" : "boliger"})`,
    price: Math.round(sum("price") / list.length / 10000) * 10000,
    area: Math.round(sum("area") / list.length),
    perM2: Math.round(sum("price") / sum("area")), // total price / total area
    bedrooms: span(list.map((c) => c.bedrooms), String),
    floor: span(list.map((c) => c.floor), (n) => `${n}.`),
    built: span(list.map((c) => c.built), String),
    sold: sold.length ? (sold.length > 1 ? `${monthYear(sold[0])}–${monthYear(sold.at(-1))}` : monthYear(sold[0])) : "–",
    meters: span(list.map((c) => c.meters), (n) => `${n} m`).replace(/ m–/, "–")
  };
}

function mostSimilar(apt, list) {
  const score = (c) => Math.abs(c.area - apt.area) / apt.area
    + (c.bedrooms != null ? Math.abs(c.bedrooms - apt.bedrooms) * 0.15 : 0.1)
    + (c.floor != null ? Math.abs(c.floor - apt.floor) * 0.03 : 0.05);
  return list.reduce((best, c, i) => (score(c) < score(list[best]) ? i : best), 0);
}

function areaTable(ctx, apt, choice) {
  const list = ctx.project.comparables;
  const isAvg = choice === "avg";
  const other = isAvg ? areaAverage(list) : list[+choice];
  const aptM2 = pricePerM2(apt);
  const otherM2 = isAvg ? other.perM2 : Math.round(other.price / other.area);
  const moveIn = parseDate(ctx.project.dates.moveIn).getFullYear();
  const sold = isAvg ? other.sold : (parseDate(other.sold) ? dmy(parseDate(other.sold)) : "–");
  const rows = [
    ["Pris", kr(apt.price), isAvg ? `ca. ${kr(other.price)}` : kr(other.price)],
    ["Areal", `${apt.area} m²`, isAvg ? `ca. ${other.area} m²` : `${other.area} m²`],
    ["Pris per m²", kr(aptM2), kr(otherM2), aptM2 < otherM2 ? 1 : otherM2 < aptM2 ? 2 : 0],
    ["Soverom", String(apt.bedrooms), isAvg ? other.bedrooms : (other.bedrooms ?? "–")],
    ["Etasje", `${apt.floor}.`, isAvg ? other.floor : (other.floor != null ? `${other.floor}.` : "–")],
    ["Byggeår", `Ny (${moveIn})`, isAvg ? other.built : (other.built ?? "–")],
    ["Solgt", "Til salgs nå", sold],
    [`Avstand fra ${ctx.project.name}`, "–", isAvg ? other.meters : (other.meters != null ? `${other.meters} m` : "–")]
  ];
  return `
    <table class="area-table">
      <caption class="visually-hidden">${esc(apt.id)} sammenlignet med ${esc(other.name)}</caption>
      <thead><tr><td></td><th scope="col">${esc(apt.id)}</th><th scope="col">${esc(isAvg ? "Snitt i området" : other.name)}</th></tr></thead>
      <tbody>${rows.map(([label, a, b, best]) => `
        <tr><th scope="row">${esc(label)}</th>
          <td${best === 1 ? ' class="best"' : ""}>${esc(a)}</td>
          <td${best === 2 ? ' class="best"' : ""}>${esc(String(b))}</td></tr>`).join("")}
      </tbody>
    </table>
    <p class="area-table__note">Grønt = lavest pris per m².</p>`;
}

function areaContent(ctx, apt) {
  const list = ctx.project.comparables;
  const avg = areaAverage(list);
  const aptM2 = pricePerM2(apt);
  const diff = Math.round(((avg.perM2 - aptM2) / avg.perM2) * 100);
  const verdict = diff > 0 ? `${diff} % lavere enn` : diff < 0 ? `${-diff} % høyere enn` : "omtrent det samme som";
  const start = mostSimilar(apt, list);
  return `
    <h2 id="overlay-title">Sammenlign med boliger i området</h2>
    <p class="sheet__lead">Slik er ${esc(apt.id)} priset mot boliger som er solgt i nærheten.</p>
    <div class="area-summary">
      <strong>${kr(aptM2)} per m²</strong>
      <p>Det er ${verdict} snittet i området, som er ${kr(avg.perM2)} per m².</p>
    </div>
    <label class="area-choice">
      <span>Sammenlign ${esc(apt.id)} med</span>
      <select id="area-choice">
        <option value="avg">${esc(avg.name)}</option>
        <optgroup label="Solgte boliger">
          ${list.map((c, i) => `<option value="${i}"${i === start ? " selected" : ""}>${esc(c.name)} · ${c.area} m²${i === start ? " (mest lik)" : ""}</option>`).join("")}
        </optgroup>
      </select>
    </label>
    <div id="area-table" aria-live="polite">${areaTable(ctx, apt, String(start))}</div>
    <div class="note note--warm">
      <strong>Kilde</strong>
      <p>Boliger solgt i nærheten av ${esc(ctx.project.name)}. Pris per m² er salgspris delt på areal.</p>
      <p><small>Fiktive tall i prototypen.</small></p>
    </div>
    <button class="btn btn-primary btn-block" type="button" data-close>Skjønner</button>`;
}

function fordelingContent(ctx) {
  const b = buyerForProject(ctx);
  const q = b.queuePosition;
  const registered = parseDate(b.registeredAt);
  const [first, second] = getRanking(ctx);
  const choices = bindings(ctx).recommendedChoices;

  let example = "";
  if (first && second && q > 1) {
    const before = Math.max(1, Math.round(q * 0.4));
    example = `
      <div class="queue">
        <div><span><strong>Nr. ${before}</strong><small>Favoritt 1: ${esc(first.id)}</small></span><strong>Får ${esc(first.id)}</strong></div>
        <div><span><strong>Du, nr. ${q}</strong><small>Favoritt 1: ${esc(first.id)}</small></span><span class="taken">Opptatt</span></div>
        <div><span><strong>Du, nr. ${q}</strong><small>Favoritt 2: ${esc(second.id)}</small></span><span class="gets">Du får ${esc(second.id)} ✓</span></div>
      </div>`;
  }
  return `
    <h2 id="overlay-title">Slik fordeles boligene</h2>
    <p class="sheet__lead">Likt for alle: den som meldte interesse først, får velge først.</p>
    <ol class="steps">
      <li><span class="steps__num">1</span><div>
        <h3>Du er nr. ${q ?? "–"} i køen</h3>
        <p>Regnet fra datoen du meldte interesse${registered ? `, ${shortDate(registered)} ${registered.getFullYear()}` : ""}.</p></div></li>
      <li><span class="steps__num">2</span><div>
        <h3>Køplassen gjelder hele prosjektet</h3>
        <p>Det spiller ingen rolle om du sender i dag eller rett før fristen.</p></div></li>
      <li><span class="steps__num">3</span><div>
        <h3>Hvis noen foran deg velger samme leilighet</h3>
        <p>Da går vi videre til din neste favoritt.</p>
        ${example}
        <p class="green-text">Derfor lønner det seg å rangere ${choices} favoritter.</p></div></li>
    </ol>
    <div class="note note--warm">
      <strong>Ingen kan kjøpe seg foran i køen</strong>
      <p>Du får se hvilken leilighet du får før du signerer noe.</p>
    </div>
    <button class="btn btn-primary btn-block" type="button" data-close>Skjønner</button>`;
}

function initOverlay(ctx) {
  const overlay = document.createElement("div");
  overlay.className = "overlay";
  overlay.innerHTML = `<div class="sheet" role="dialog" aria-modal="true" aria-labelledby="overlay-title"></div>`;
  document.body.appendChild(overlay);
  const sheet = overlay.querySelector(".sheet");
  let lastTrigger = null;

  const open = (trigger) => {
    const apt = ctx.current || ctx.apartments[0];
    if (trigger.dataset.open === "regn" && !apt) return;
    const kind = trigger.dataset.open;
    sheet.innerHTML = kind === "fordeling" ? fordelingContent(ctx) : kind === "omrade" ? areaContent(ctx, apt) : regnContent(ctx, apt);
    overlay.classList.add("is-open");
    document.body.style.overflow = "hidden";
    lastTrigger = trigger;
    // The area comparison starts at its dropdown, so the summary at the top stays in view
    (sheet.querySelector("#area-choice") || sheet.querySelector("[data-close]")).focus();
  };
  const close = () => {
    overlay.classList.remove("is-open");
    document.body.style.overflow = "";
    if (lastTrigger) lastTrigger.focus();
  };
  document.addEventListener("click", (e) => {
    const opener = e.target.closest("[data-open]");
    if (opener) { e.preventDefault(); open(opener); }
    if (e.target.closest("[data-close]") || e.target === overlay) close();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && overlay.classList.contains("is-open")) close();
  });
  // Sammenlign med boliger i området: pick what to compare with
  sheet.addEventListener("change", (e) => {
    if (e.target.id === "area-choice") setHTML("area-table", areaTable(ctx, ctx.current, e.target.value));
  });
}

/* ---------- "Spør en spesialist": button in the bottom right corner ----------
   Shown on every page except the invitation email. The question is about the
   apartment the buyer is looking at (or their top favourite), but they can pick
   another one or ask about the project in general.
   Prototype: questions are only kept in the browser for the session. In a real
   solution they would be sent to EIER's sales team. */
const SPECIALIST_QUICK = [
  "Hva blir felleskostnadene?",
  "Hvilke tilvalg kan jeg gjøre på kjøkken og bad?",
  "Kan jeg få se planløsningen?",
  "Når får jeg vite nøyaktig innflyttingsdato?"
];

function initSpecialist(ctx) {
  const key = `sporsmal:${ctx.project.id}`;
  let chosen = "";

  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "specialist-btn";
  btn.setAttribute("aria-haspopup", "dialog");
  btn.setAttribute("aria-expanded", "false");
  btn.setAttribute("aria-controls", "specialist");
  btn.innerHTML = `
    <svg width="22" height="22" viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
      <path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1-4.6A8 8 0 1 1 21 12Z"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.3 2.4c-.5.2-.8.6-.8 1.1v.5"/><path d="M12 16.5h0"/>
    </svg>
    <span class="specialist-btn__text">Spør en spesialist</span>`;

  const panel = document.createElement("div");
  panel.className = "specialist";
  panel.id = "specialist";
  panel.hidden = true;
  panel.setAttribute("role", "dialog");
  panel.setAttribute("aria-labelledby", "specialist-title");

  const status = document.createElement("p");
  status.className = "visually-hidden";
  status.setAttribute("role", "status");

  document.body.append(panel, btn, status);
  document.body.classList.add("has-specialist");

  // The apartment on screen, otherwise the buyer's first choice
  const defaultApt = () => ctx.current || getRanking(ctx)[0] || null;

  function render() {
    const asked = store.get(key) || [];
    // Favourites (❤) get a star and come first
    const favs = getFavourites(ctx);
    const option = (a) => `<option value="${esc(a.id)}"${a.id === chosen ? " selected" : ""}>${favs.includes(a) ? "★ " : ""}${esc(a.id)} · ${a.floor}. etasje · ${a.area} m²</option>`;
    const others = ctx.apartments.filter((a) => !favs.includes(a));
    const options = `<option value="">Prosjektet generelt</option>` + (favs.length
      ? `<optgroup label="Favorittene dine">${favs.map(option).join("")}</optgroup>`
        + (others.length ? `<optgroup label="Andre leiligheter">${others.map(option).join("")}</optgroup>` : "")
      : ctx.apartments.map(option).join(""));

    panel.innerHTML = `
      <div class="specialist__head">
        <span class="specialist__avatar" aria-hidden="true">E</span>
        <div>
          <h2 id="specialist-title">Spør en spesialist</h2>
          <p>En boligrådgiver hos EIER svarer innen én virkedag.</p>
        </div>
        <button type="button" class="icon-btn" data-specialist-close aria-label="Lukk">✕</button>
      </div>

      ${asked.length ? `
      <ol class="specialist__thread" aria-label="Spørsmålene dine">
        ${asked.map((q) => `
          <li>
            <span class="specialist__about">${esc(q.aptId || "Prosjektet generelt")} · ${esc(q.time)}</span>
            <p>${esc(q.text)}</p>
            <span class="specialist__sent">✓ Sendt. Du får svar på SMS og e-post.</span>
          </li>`).join("")}
      </ol>` : ""}

      <form class="specialist__form" novalidate>
        <label class="specialist__label" for="specialist-apt">Spørsmålet gjelder</label>
        <select class="specialist__input" id="specialist-apt">${options}</select>

        <p class="specialist__label" id="specialist-quick-label">Vanlige spørsmål</p>
        <div class="option-chips" role="group" aria-labelledby="specialist-quick-label">
          ${SPECIALIST_QUICK.map((q) => `<button type="button" class="chip specialist__chip" data-quick>${esc(q)}</button>`).join("")}
        </div>

        <label class="specialist__label" for="specialist-text">Ditt spørsmål</label>
        <textarea class="specialist__input" id="specialist-text" rows="3" maxlength="1000"
          placeholder="Skriv spørsmålet ditt her" aria-describedby="specialist-error"></textarea>
        <p class="specialist__error" id="specialist-error" hidden>Skriv et spørsmål før du sender.</p>

        <button class="btn btn-primary btn-block" type="submit">Send spørsmålet</button>
        <p class="specialist__note">Prototype: spørsmålet sendes ikke på ekte.</p>
      </form>`;

    const thread = panel.querySelector(".specialist__thread");
    if (thread) thread.scrollTop = thread.scrollHeight;
  }

  const isOpen = () => !panel.hidden;
  function open() {
    chosen = defaultApt()?.id ?? "";
    render();
    panel.hidden = false;
    btn.setAttribute("aria-expanded", "true");
    panel.querySelector("#specialist-text").focus();
  }
  function close(returnFocus = true) {
    panel.hidden = true;
    btn.setAttribute("aria-expanded", "false");
    if (returnFocus) btn.focus();
  }

  btn.addEventListener("click", () => (isOpen() ? close() : open()));

  // Clicking anywhere outside the box closes it (focus stays where the buyer clicked)
  document.addEventListener("pointerdown", (e) => {
    if (isOpen() && !panel.contains(e.target) && !btn.contains(e.target)) close(false);
  });

  panel.addEventListener("click", (e) => {
    if (e.target.closest("[data-specialist-close]")) { close(); return; }
    const quick = e.target.closest("[data-quick]");
    if (quick) {
      const text = panel.querySelector("#specialist-text");
      text.value = quick.textContent;
      text.removeAttribute("aria-invalid");
      panel.querySelector("#specialist-error").hidden = true;
      text.focus();
    }
  });

  panel.addEventListener("change", (e) => {
    if (e.target.id === "specialist-apt") chosen = e.target.value;
  });

  panel.addEventListener("submit", (e) => {
    e.preventDefault();
    const text = panel.querySelector("#specialist-text");
    const question = text.value.trim();
    if (!question) {
      text.setAttribute("aria-invalid", "true");
      panel.querySelector("#specialist-error").hidden = false;
      text.focus();
      return;
    }
    const now = new Date();
    const asked = store.get(key) || [];
    asked.push({ aptId: chosen, text: question, time: `${dm(now)} ${hhmm(now)}` });
    store.set(key, asked);
    render();
    status.textContent = "Spørsmålet er sendt. Du får svar innen én virkedag.";
    panel.querySelector("#specialist-text").focus();
  });

  document.addEventListener("keydown", (e) => {
    // Let an open overlay (Slik regner vi, filtre) handle Escape first
    if (e.key === "Escape" && isOpen() && !document.querySelector(".overlay.is-open")) close();
  });
}

/* ---------- 04 - Sun slider + season ----------
   Says whether the balcony has sun at the hour on the slider */
/* [from, to] from the Excel file, null = no sun, otherwise the standard hours for the sun type */
function sunWindow(apt, season) {
  return apt.sunHours && season in apt.sunHours ? apt.sunHours[season] : SUN[apt.sun].hours[season];
}

function sunAt(apt, season, hour) {
  const window = sunWindow(apt, season);
  const [up, down] = DAYLIGHT[season];
  if (hour < up || hour >= down) return { state: "night", title: "🌙 Solen har gått ned", detail: "Det er mørkt ute." };
  if (!window) return { state: "shade", title: "⛅ Skygge på balkongen", detail: `Balkongen får ikke sol om ${season}en.` };
  const [from, to] = window;
  if (hour >= from && hour < to) return { state: "sun", title: "☀️ Sol på balkongen", detail: `Sol frem til kl. ${pad(to)}.` };
  if (hour < from) return { state: "shade", title: "⛅ Skygge på balkongen", detail: `Solen kommer til balkongen kl. ${pad(from)}.` };
  return { state: "shade", title: "⛅ Skygge på balkongen", detail: `Balkongen hadde sol kl. ${pad(from)}–${pad(to)}.` };
}

function initSun(apt) {
  const slider = document.getElementById("sun-slider");
  if (!slider) return;
  const card = document.getElementById("sun-card");
  let season = "sommer";

  const update = () => {
    const hour = +slider.value;
    const s = sunAt(apt, season, hour);
    const window = sunWindow(apt, season);
    const [from, to] = window || [0, 0];
    const [min, max] = SLIDER_HOURS[season];
    setText("sun-time", `Kl. ${pad(hour)}:00`);
    setText("sun-status", s.title);
    setText("sun-detail", s.detail);
    setText("sun-summary", window ? `Sol på balkongen kl. ${pad(from)}–${pad(to)} om ${season}en` : `Ingen sol på balkongen om ${season}en`);
    card.classList.toggle("sun--shade", s.state === "shade");
    card.classList.toggle("sun--night", s.state === "night");
    slider.setAttribute("aria-valuetext", `Kl. ${pad(hour)}:00. ${s.title.replace(/^\S+\s/, "")}`);

    // Mark the sunny hours on the bar under the slider
    const pct = (h) => Math.min(100, Math.max(0, ((h - min) / (max - min)) * 100));
    const bar = document.getElementById("sun-bar");
    bar.style.left = `${pct(from)}%`;
    bar.style.width = `${Math.max(0, pct(to) - pct(from))}%`;
  };

  // Start at a sunny hour in summer
  const summer = sunWindow(apt, "sommer");
  const start = SUN[apt.sun].hour;
  slider.value = !summer || (start >= summer[0] && start < summer[1]) ? start : summer[0];
  slider.addEventListener("input", update);

  document.querySelectorAll(".toggle button").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".toggle button").forEach((b) => {
        b.classList.remove("is-active");
        b.setAttribute("aria-pressed", "false");
      });
      btn.classList.add("is-active");
      btn.setAttribute("aria-pressed", "true");
      season = btn.dataset.season;
      // Shorter day in winter
      [slider.min, slider.max] = SLIDER_HOURS[season];
      if (+slider.value > +slider.max) slider.value = slider.max;
      if (+slider.value < +slider.min) slider.value = slider.min;
      update();
    });
  });
  update();
}

/* ---------- «<- Tilbake» -> previous screen ---------- */
document.querySelectorAll("[data-back]").forEach((link) => {
  link.addEventListener("click", (e) => {
    if (history.length > 1) {
      e.preventDefault();
      history.back();
    }
  });
});

/* Start: load buyer + project, check, render */
(async function init() {
  let projectFile = "";
  try {
    const buyer = await loadJSON(BUYER_FILE);
    // The invitation email always belongs to the buyer's own project
    const page = document.body.dataset.page;
    const projectId = page === "mail"
      ? param("project") || buyer.projectId
      : param("project") || store.get("project") || buyer.projectId;
    if (!/^[a-z0-9-]+$/.test(projectId || "")) throw new Error(`Ugyldig prosjekt-id «${projectId}»`);
    projectFile = `data/${projectId}.xlsx`;
    const res = await fetch(projectFile, { cache: "no-cache" });
    if (!res.ok) throw new Error(`Fant ikke ${projectFile} (${res.status})`);
    const book = await XlsxReader.read(await res.arrayBuffer());
    const { project, errors, warnings } = projectFromWorkbook(book, projectId);
    store.set("project", projectId);

    const fileName = projectFile.split("/").pop();
    if (errors.length) showBanner(`Feil i Excel-filen ${fileName}`, errors, "error");
    if (warnings.length) showBanner(`Sjekk Excel-filen ${fileName}`, warnings, "warning");
    if (!project || !project.apartments.length) return; // nothing sensible to show
    checkImages(project, fileName);
    const apartments = project.apartments;

    const list = apartments.map((a) => enrich(a, project));
    const ctx = { project, buyer, apartments: list, byId: new Map(list.map((a) => [a.id, a])), current: null };

    if (page !== "mail") document.title = `${project.name} · ${document.title}`;
    pages[page]?.(ctx);
    applyBindings(ctx);
    initOverlay(ctx);
    initStepper(ctx);
    if (page !== "mail") initSpecialist(ctx);
  } catch (err) {
    console.error(err);
    const fileHint = location.protocol === "file:"
      ? ["Siden er åpnet som en fil. Nettleseren tillater ikke å laste data da.",
         "Start en lokal webserver i mappen (f.eks. «python3 -m http.server») og åpne http://localhost:8000."]
      : [err.message];
    showBanner("Kunne ikke laste dataene", fileHint, "error");
  } finally {
    document.body.classList.remove("is-loading");
  }
})();
