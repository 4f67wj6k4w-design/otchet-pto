/* Отчёт ПТО · ГК КРАШМАШ — выгрузка в PDF и Excel прямо в браузере (без сервера).
   Работает на компьютере, на Android и в Safari на iPhone, в том числе в приложении на экране «Домой» (PWA).

   Вызов:  await PTOExport.run({kind, format, raw, month, planMonth, scope, onlyApproved, user})
     kind:   "plan" | "planfact" | "objects" | "ks" | "gar" | "pays" | "full"
     format: "pdf" | "xlsx"
     raw:    объект RAW страницы {objects, ks, pays, plan, gar, notes, kpi, firms, ds, reports}
     month:  "YYYY-MM"; по умолчанию: plan — следующий месяц от сегодня, остальные — последний месяц с КС-2.
             Для full — месяц план-факта, КС и поступлений; месяц планов — planMonth (по умолчанию следующий).
     scope:  массив названий объектов (или строка через «;») — только эти объекты; null — весь отдел.
     onlyApproved: true — в планы попадают только согласованные (RAW.reports, type "plan"). По умолчанию false.
     user:   ФИО (строка) или {name, role}; ФИО пишется в подвал. role "dir" — данные уже отобраны сервером.
     download: false — только сформировать файл, не скачивать (для проверки).
   Возвращает Promise<{filename, mime, blob, size}>. Ошибки — reject(Error) с текстом на русском.

   Библиотеки (pdfmake 0.2.20, ExcelJS 4.4.0) подключаются с CDN при первом вызове: jsdelivr → unpkg → cdnjs, с проверкой SRI.
   Шрифты IBM Plex (лицензия SIL OFL 1.1) — из папки fonts/ рядом с этим файлом. */
(function (root) {
"use strict";
if (root.PTOExport && root.PTOExport.version) return;

const VERSION = "1.1";
const COMPANY = "ГК КРАШМАШ";
const BRAND = "#2E671F";
const C = {
  G: BRAND, G_LIGHT: "#E6EFE3", G_PALE: "#F4F8F2", GRID: "#B9C6B4", INK: "#1E2A1B", MUTED: "#5E6B5A",
  RED: "#B3261E", RED_BG: "#FBE7E5", AMB: "#8A5A00", AMB_BG: "#FFF3D6", GRN: "#1F6B2A", GRN_BG: "#E3F1E0"
};
const TONE = { r: [C.RED, C.RED_BG], a: [C.AMB, C.AMB_BG], g: [C.GRN, C.GRN_BG] };
const NBSP = "\u00a0", MINUS = "\u2212";
const NO_RESP = "Не назначен";
const MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"];
const MONTHS_GEN = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября", "ноября", "декабря"];
const MONTHS_PREP = ["январе", "феврале", "марте", "апреле", "мае", "июне", "июле", "августе", "сентябре", "октябре", "ноябре", "декабре"];
const BASE_MONTH = "2026-01";      // «Выполнено до 01.01.2026» — всё, что раньше, в журнал не входит (как в PTO.objectRows)
const ST_OK = "Согласован", ST_SENT = "На проверке", ST_RET = "На доработке", ST_DRAFT = "Черновик";

const KINDS = {
  plan: "Планы на месяц", planfact: "План-факт за месяц", objects: "Реестр действующих объектов",
  ks: "Журнал КС за месяц", gar: "Гарантийные удержания", pays: "Поступления", full: "Полный отчёт"
};

const LIBS = {
  pdf: {
    name: "pdfmake 0.2.20", ok: () => root.pdfMake && root.pdfMake.createPdf,
    integrity: "sha384-G23ofMOEI98f9UnroUBjDi6Ll55Y5E6bOX4VAMJo0nIbuQRIxzn0g4athUOb58zs",
    urls: ["https://cdn.jsdelivr.net/npm/pdfmake@0.2.20/build/pdfmake.min.js",
           "https://unpkg.com/pdfmake@0.2.20/build/pdfmake.min.js",
           "https://cdnjs.cloudflare.com/ajax/libs/pdfmake/0.2.20/pdfmake.min.js"]
  },
  xlsx: {
    name: "ExcelJS 4.4.0", ok: () => root.ExcelJS && root.ExcelJS.Workbook,
    integrity: "sha384-Pqp51FUN2/qzfxZxBCtF0stpc9ONI6MYZpVqmo8m20SoaQCzf+arZvACkLkirlPz",
    urls: ["https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js",
           "https://unpkg.com/exceljs@4.4.0/dist/exceljs.min.js",
           "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js"]
  }
};
const FONT_FILES = {
  "IBMPlexSansCondensed-Regular.ttf": "PTOX Plex", "IBMPlexSansCondensed-SemiBold.ttf": "PTOX Plex SB",
  "IBMPlexSansCondensed-Bold.ttf": "PTOX Plex B", "IBMPlexMono-Regular.ttf": "PTOX Mono", "IBMPlexMono-SemiBold.ttf": "PTOX Mono SB"
};
const SCRIPT_BASE = (function () {
  try { const s = document.currentScript && document.currentScript.src; if (s) return new URL(".", s).href; } catch (e) {}
  try { const list = document.getElementsByTagName("script"); for (let i = list.length - 1; i >= 0; i--) if (/pto-export\.js(\?|$)/.test(list[i].src)) return new URL(".", list[i].src).href; } catch (e) {}
  return new URL(".", location.href).href;
})();
const LOGO = "data:image/jpeg;base64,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";
const LOGO_W = 204, LOGO_H = 82;

// =====================================================================================  форматирование
const pad = n => String(n).padStart(2, "0");
const has = v => !(v === null || v === undefined || v === "");
const num = v => { if (!has(v)) return 0; if (typeof v === "number") return isFinite(v) ? v : 0; const x = parseFloat(String(v).replace(/[\s\u00a0]/g, "").replace(",", ".")); return isFinite(x) ? x : 0; };
const numOrNull = v => has(v) ? num(v) : null;
const isoDate = d => d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
function msk(d) {               // дата и время по Москве (как в базе): {iso, text}
  try {
    const f = new Intl.DateTimeFormat("ru-RU", { timeZone: "Europe/Moscow", year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", hourCycle: "h23" });
    const p = {}; f.formatToParts(d).forEach(x => { p[x.type] = x.value; });
    if (p.year && p.month && p.day) return { iso: p.year + "-" + p.month + "-" + p.day, text: p.day + "." + p.month + "." + p.year + " " + p.hour + ":" + p.minute };
  } catch (e) {}
  return { iso: isoDate(d), text: pad(d.getDate()) + "." + pad(d.getMonth() + 1) + "." + d.getFullYear() + " " + pad(d.getHours()) + ":" + pad(d.getMinutes()) };
}
const addM = (m, n) => { let [y, mo] = m.split("-").map(Number); mo += n; y += Math.floor((mo - 1) / 12); mo = ((mo - 1) % 12 + 12) % 12 + 1; return y + "-" + pad(mo); };
const mname = m => MONTHS[+m.slice(5, 7) - 1] + " " + m.slice(0, 4);
const mgen = m => MONTHS_GEN[+m.slice(5, 7) - 1] + " " + m.slice(0, 4);
const mdot = m => m.slice(5, 7) + "." + m.slice(0, 4);
const mfile = m => m.slice(5, 7) + "_" + m.slice(0, 4);
const normDate = s => {           // в ISO ГГГГ-ММ-ДД; принимает и ДД.ММ.ГГГГ
  if (!has(s)) return "";
  if (s instanceof Date) return isoDate(s);
  s = String(s).trim(); let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (m) return m[3] + "-" + pad(m[2]) + "-" + pad(m[1]);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[0] : s;
};
const normMonth = s => { if (!has(s)) return ""; s = String(s).trim(); let m = s.match(/^(\d{4})-(\d{2})/); if (m) return m[1] + "-" + m[2]; m = s.match(/^(\d{1,2})\.(\d{4})$/); if (m) return m[2] + "-" + pad(m[1]); m = s.match(/^\d{1,2}\.(\d{1,2})\.(\d{4})/); return m ? m[2] + "-" + pad(m[1]) : ""; };
const ru = s => { s = normDate(s); return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s.slice(8, 10) + "." + s.slice(5, 7) + "." + s.slice(0, 4) : (s || ""); };
const group3 = s => s.replace(/\B(?=(\d{3})+(?!\d))/g, NBSP);
function money(x) { if (x === null || x === undefined || !isFinite(x)) return "—"; const r = Math.round(x); return (r < 0 ? MINUS : "") + group3(String(Math.abs(r))); }
function signed(x) { const r = Math.round(x); return (r > 0 ? "+" : r < 0 ? MINUS : "") + group3(String(Math.abs(r))); }
function mln(x) { const v = Math.abs(x) / 1e6, s = v.toFixed(1).split("."); return (x < 0 ? MINUS : "") + group3(s[0]) + "," + s[1] + NBSP + "млн"; }
function pct(x, d) { if (x === null || x === undefined || !isFinite(x)) return "—"; const s = (Math.abs(x) * 100).toFixed(d || 0).split("."); return (x < 0 ? MINUS : "") + group3(s[0]) + (s[1] ? "," + s[1] : "") + NBSP + "%"; }
function plural(n, one, few, many) { n = Math.abs(n) % 100; if (n >= 11 && n <= 19) return many; n %= 10; return n === 1 ? one : n >= 2 && n <= 4 ? few : many; }
const nObj = n => n + " " + plural(n, "объект", "объекта", "объектов");
const keyName = s => String(s || "").trim().replace(/\s+/g, " ").toLowerCase();
function tone(s) {
  s = String(s || "").toLowerCase();
  if (!s) return null;
  if (s === "согласован" || s === "согласована" || s === "подписана" || s === "оплачена") return "g";
  if (s.indexOf("провер") >= 0 || s === "частично" || s.indexOf("на согласовании") >= 0) return "a";
  if (s.indexOf("доработ") >= 0 || s.indexOf("не ") === 0) return "r";
  return null;
}

// =====================================================================================  данные
function prepare(raw, o) {
  if (!raw || typeof raw !== "object") throw new Error("Нет данных: таблица ещё не загружена.");
  const today = o.today || msk(new Date()).iso;
  let scope = o.scope;
  if (typeof scope === "string") scope = scope.split(/[;\n]/).map(s => s.trim()).filter(Boolean);
  const scopeSet = Array.isArray(scope) ? new Set(scope.map(keyName)) : null;
  const inScope = name => !scopeSet || scopeSet.has(keyName(name));
  const arr = a => Array.isArray(a) ? a : [];
  const allObjects = arr(raw.objects).filter(x => x && has(x.name));
  const ks = arr(raw.ks).filter(k => k && inScope(k.obj)).map(k => Object.assign({}, k, { month: normMonth(k.month), date: normDate(k.date), payDate: normDate(k.payDate) }));
  const plan = arr(raw.plan).filter(p => p && inScope(p.obj)).map(p => Object.assign({}, p, { month: normMonth(p.month) }));
  const reports = arr(raw.reports);
  const serverApproved = o.role === "dir" || o.serverFiltered === true;   // у ГД сервер уже оставил только согласованное

  // дубли — по всему справочнику
  const cnt = {}; allObjects.forEach(x => { const k = keyName(x.name); cnt[k] = (cnt[k] || 0) + 1; });
  const byName = {}; allObjects.forEach(x => { if (!byName[keyName(x.name)]) byName[keyName(x.name)] = x; });

  // планы и КС привязаны к объекту по названию. У дублей названия строки плана раздаются по порядку
  // (первая строка — первому объекту и т. д.), КС — первому объекту; итоги не задваиваются.
  const planRows = {}, factMap = {}, done26 = {};
  plan.forEach(p => { const k = keyName(p.obj) + "|" + p.month; (planRows[k] = planRows[k] || []).push(num(p.sum)); });
  ks.forEach(k => {
    if (!has(k.ks2)) return; const n = keyName(k.obj);
    factMap[n + "|" + k.month] = (factMap[n + "|" + k.month] || 0) + num(k.ks2);
    if (k.month >= BASE_MONTH) done26[n] = (done26[n] || 0) + num(k.ks2);
  });
  const repMap = {};
  reports.forEach(r => { if (!r) return; const t = r.type || r.kind; repMap[t + "|" + keyName(r.obj) + "|" + normMonth(r.month)] = r.status || r.st || ""; });

  const seen = {}, dupIdx = new Map();
  allObjects.forEach(x => { const k = keyName(x.name); dupIdx.set(x, seen[k] = (k in seen ? seen[k] + 1 : 0)); });
  const objects = allObjects.filter(x => inScope(x.name)).map(x => {
    const n = keyName(x.name), di = dupIdx.get(x), sum = numOrNull(x.sum), doneAll = num(x.done0) + (di === 0 ? (done26[n] || 0) : 0);
    return {
      di,
      src: x, id: x.id, name: String(x.name).trim(), resp: String(x.resp || "").trim(), pto: String(x.pto || "").trim(),
      status: String(x.status || "").trim(), contract: x.contract || "", due: normDate(x.due), sum, doneAll,
      remain: sum === null ? null : sum - doneAll, dup: cnt[n] > 1,
      over: sum !== null && sum > 0 && doneAll > sum + 0.5,
      expired: !!(x.due && normDate(x.due) < today && sum !== null && sum - doneAll > 0.5 && x.status !== "Завершён")
    };
  });
  const lastKs = (function () {
    const cur = today.slice(0, 7), ms = ks.filter(k => has(k.ks2) && num(k.ks2) !== 0 && k.month && k.month <= cur).map(k => k.month);
    const all = arr(raw.ks).map(k => normMonth(k && k.month)).filter(m => m && m <= cur);
    const list = ms.length ? ms : all;
    return list.length ? list.reduce((a, b) => a > b ? a : b) : addM(cur, -1);
  })();
  return {
    raw, today, scope: scopeSet ? scope : null, objects, ks, byName, cnt, serverApproved,
    gar: arr(raw.gar).filter(g => g && inScope(g.obj)), pays: arr(raw.pays).filter(p => p && inScope(p.obj)),
    planOf: (o, m) => {
      const L = planRows[keyName(o.name) + "|" + m]; if (!L) return 0;
      const di = o.di || 0, last = di === cnt[keyName(o.name)] - 1;
      return di >= L.length ? 0 : last ? L.slice(di).reduce((a, b) => a + b, 0) : L[di];
    },
    factOf: (o, m) => (o.di || 0) === 0 ? (factMap[keyName(o.name) + "|" + m] || 0) : 0,
    rep: (t, name, m) => repMap[t + "|" + keyName(name) + "|" + m] || "",
    lastKs, nextMonth: addM(today.slice(0, 7), 1)
  };
}

function groupByResp(rows, valueOf) {
  const g = {};
  rows.forEach(r => { const k = r.o.resp || NO_RESP; (g[k] = g[k] || []).push(r); });
  return Object.keys(g).map(k => ({ label: k, rows: g[k].sort((a, b) => valueOf(b) - valueOf(a)), total: g[k].reduce((s, r) => s + valueOf(r), 0) }))
    .sort((a, b) => (a.label === NO_RESP) - (b.label === NO_RESP) || b.total - a.total);
}
function nameCell(o) { return o.dup ? { v: o.name + " (дубль)", tone: "a" } : o.name; }

// ---------- описание разделов: одна модель — два вида вывода (PDF и Excel)
// cols: {k, h, w (мм в PDF), x (ширина в Excel, знаков), t: int|txt|name|num|pct|pct1, sum, ratio:[числ,знам], diff:[a,b], pfx: текст при пустом знаменателе}
function secPlans(D, pm, onlyApproved) {
  const active = D.objects.filter(o => o.status === "В работе");
  let rows = active.filter(o => D.planOf(o, pm) > 0).map(o => {
    const p = D.planOf(o, pm), st = D.serverApproved ? ST_OK : (D.rep("plan", o.name, pm) || ST_DRAFT);
    return { o, p, st };
  });
  const submitted = rows.length, submittedSum = rows.reduce((s, r) => s + r.p, 0);
  if (onlyApproved) rows = rows.filter(r => r.st === ST_OK);
  const n = rows.length, total = rows.reduce((s, r) => s + r.p, 0);
  const cols = [
    { k: "i", h: "№", w: 9, x: 5, t: "int" },
    { k: "name", h: "Объект", w: onlyApproved ? 72 : 56, x: 46, t: "name" },
    { k: "resp", h: "Руководитель проекта", w: onlyApproved ? 28 : 24, x: 18, t: "txt" },
    { k: "pto", h: "Специалист ПТО", w: onlyApproved ? 32 : 28, x: 18, t: "txt" },
    { k: "sum", h: "Сумма договора, руб", w: 28.5, x: 16, t: "num", sum: true },
    { k: "done", h: "Выполнено накопительно, руб", w: 28.5, x: 16, t: "num", sum: true },
    { k: "rem", h: "Остаток по договору, руб", w: 28.5, x: 16, t: "num", sum: true },
    { k: "plan", h: "План " + mdot(pm) + ", руб", w: 27.5, x: 16, t: "num", sum: true, bold: true },
    { k: "share", h: "Доля плана в остатке", w: onlyApproved ? 19 : 16.5, x: 10, t: "pct", ratio: ["plan", "rem"] }
  ];
  if (!onlyApproved) cols.push({ k: "st", h: "Статус плана", w: 26, x: 14, t: "txt" });
  const flags = { over: 0, dup: 0, done: 0 };
  const mk = r => {
    const o = r.o, row = { i: 0, name: nameCell(o), resp: o.resp || "—", pto: o.pto || "—", sum: o.sum, done: o.doneAll, rem: o.remain, plan: r.p, st: { v: r.st, tone: tone(r.st) } };
    if (o.remain !== null && r.p > o.remain + 0.5) { flags.over++; row.plan = { v: r.p, tone: "r" }; row._tone = { share: "r" }; }
    if (o.over) { flags.done++; row.done = { v: o.doneAll, tone: "r" }; row.rem = { v: o.remain, tone: "r" }; }
    if (o.dup) flags.dup++;
    return row;
  };
  const groups = groupByResp(rows, r => r.p).map(g => ({ label: g.label, rows: g.rows.map(mk) }));
  const cntSt = s => rows.filter(r => r.st === s).length, sumSt = s => rows.filter(r => r.st === s).reduce((a, r) => a + r.p, 0);
  const kpis = [
    { l: "Объектов с планом", v: String(n), s: "из " + active.length + " действующих", xl: { f: "count" } },
    { l: "Сумма плана месяца", v: mln(total) + " руб", s: money(total) + " руб", xl: { ref: "plan", fmt: "num" } }
  ];
  if (onlyApproved) {
    kpis.push({ l: "Согласовано", v: n + " из " + submitted, s: "поданных планов" });
    kpis.push({ l: "Не вошли (не согласованы)", v: String(submitted - n), s: mln(submittedSum - total) + " руб" });
  } else {
    kpis.push({ l: "Согласовано", v: cntSt(ST_OK) + " из " + n, s: mln(sumSt(ST_OK)) + " руб · " + pct(total ? sumSt(ST_OK) / total : null), xl: { countif: ["st", ST_OK] } });
    kpis.push({ l: "На проверке / на доработке", v: cntSt(ST_SENT) + " / " + cntSt(ST_RET), s: mln(sumSt(ST_SENT)) + " руб / " + mln(sumSt(ST_RET)) + " руб" + (cntSt(ST_DRAFT) ? " · черновиков: " + cntSt(ST_DRAFT) : "") });
  }
  let empty = "";
  if (!n) empty = onlyApproved && submitted ? "Согласованных планов на " + mname(pm) + " пока нет (подано: " + submitted + ")" : "Планы на " + mname(pm) + " ещё не поданы";
  return {
    key: "plan", sheet: "Планы", title: "Планы на " + mname(pm),
    sub: "Действующие объекты (статус «В работе») с планом на " + mname(pm) + " больше 0" + (onlyApproved ? ", только согласованные планы" : "") +
      ". Группировка по руководителю проекта, внутри группы — по сумме плана по убыванию.",
    kpis, cols, groups, empty, unit: ["объект", "объекта", "объектов"], spanTo: "pto",
    flags: flagText(flags),
    note: "Доля плана в остатке = план месяца / остаток по договору. Красным выделены объекты, где план месяца превышает остаток. «—» — остаток по договору равен 0 или меньше либо сумма договора не указана."
  };
}
function flagText(f) {
  const out = [];
  if (f.over) out.push("план больше остатка по договору — " + nObj(f.over));
  if (f.done) out.push("выполнено больше суммы договора — " + nObj(f.done));
  if (f.dup) out.push("дубль объекта в справочнике — " + f.dup + " " + plural(f.dup, "строка", "строки", "строк"));
  if (f.exp) out.push("срок договора истёк — " + nObj(f.exp));
  if (f.ks) out.push("КС по объекту не из справочника — " + f.ks + " " + plural(f.ks, "акт", "акта", "актов"));
  if (f.k3) out.push("К оплате КС-3 больше КС-2 — " + f.k3 + " " + plural(f.k3, "акт", "акта", "актов"));
  return out.length ? "Расхождения в данных (показаны как есть, выделены цветом): " + out.join("; ") + "." : "";
}

function secPlanFact(D, fm) {
  const rows = D.objects.map(o => ({ o, p: D.planOf(o, fm), f: D.factOf(o, fm) })).filter(r => r.p > 0 || r.f !== 0);
  const tp = rows.reduce((s, r) => s + r.p, 0), tf = rows.reduce((s, r) => s + r.f, 0);
  const nLow = rows.filter(r => r.p > 0 && r.f / r.p < 0.8).length, nNo = rows.filter(r => r.p > 0 && !r.f).length;
  const flags = { dup: 0, done: 0 };
  const mk = r => {
    const o = r.o, pr = r.p ? r.f / r.p : null;
    const t = pr === null ? "a" : pr >= 1 ? "g" : pr >= 0.8 ? "a" : "r";
    const fs = D.serverApproved ? (r.f ? ST_OK : "—") : (D.rep("fact", o.name, fm) || "—");
    if (o.dup) flags.dup++;
    return { name: nameCell(o), resp: o.resp || "—", status: o.status || "—", plan: r.p || null, fact: r.f || null, _tone: { pct: t, dev: r.f - r.p > 0.5 ? "g+" : r.f - r.p < -0.5 ? "r+" : null }, st: { v: fs, tone: tone(fs) } };
  };
  const groups = groupByResp(rows, r => r.p || r.f).map(g => ({ label: g.label, rows: g.rows.map(mk) }));
  return {
    key: "planfact", sheet: "План-факт", title: "План-факт за " + mname(fm),
    sub: "Все объекты с планом или фактом КС-2 за " + mname(fm) + ". Группировка по руководителю проекта. Отклонение = факт − план. Цвет: выполнение ≥ 100 % — зелёный, 80–99 % — жёлтый, ниже 80 % — красный.",
    kpis: [
      { l: "План месяца", v: mln(tp) + " руб", s: money(tp) + " руб", xl: { ref: "plan", fmt: "num" } },
      { l: "Факт КС-2", v: mln(tf) + " руб", s: money(tf) + " руб", xl: { ref: "fact", fmt: "num" } },
      { l: "Выполнение плана", v: pct(tp ? tf / tp : null), s: "отклонение " + (tf - tp >= 0 ? "+" : MINUS) + mln(Math.abs(tf - tp)) + " руб", xl: { ref: "pct", fmt: "pct" } },
      { l: "Объектов ниже 80 %", v: String(nLow), s: "из них без КС-2: " + nNo }
    ],
    cols: [
      { k: "i", h: "№", w: 9, x: 5, t: "int" }, { k: "name", h: "Объект", w: 70, x: 46, t: "name" },
      { k: "resp", h: "Руководитель проекта", w: 30, x: 18, t: "txt" }, { k: "status", h: "Статус объекта", w: 27, x: 14, t: "txt" },
      { k: "plan", h: "План " + mdot(fm) + ", руб", w: 30, x: 16, t: "num", sum: true }, { k: "fact", h: "Факт КС-2, руб", w: 30, x: 16, t: "num", sum: true },
      { k: "pct", h: "% выполнения", w: 22, x: 11, t: "pct", ratio: ["fact", "plan"], pfx: "вне плана" },
      { k: "dev", h: "Отклонение, руб", w: 30, x: 16, t: "num", diff: ["fact", "plan"] }, { k: "st", h: "Статус факта", w: 25, x: 14, t: "txt" }
    ],
    groups, empty: rows.length ? "" : "Данных нет: за " + mname(fm) + " нет ни планов, ни КС-2", unit: ["объект", "объекта", "объектов"], spanTo: "status",
    flags: flagText(flags)
  };
}

function secObjects(D) {
  const rows = D.objects.filter(o => o.status === "В работе").map(o => ({ o }));
  const ts = rows.reduce((s, r) => s + (r.o.sum || 0), 0), td = rows.reduce((s, r) => s + r.o.doneAll, 0), tr = rows.reduce((s, r) => s + (r.o.remain || 0), 0);
  const flags = { dup: 0, done: 0, exp: 0 };
  const mk = r => {
    const o = r.o, row = { name: nameCell(o), resp: o.resp || "—", pto: o.pto || "—", contract: o.contract || "—", due: o.due ? ru(o.due) : "—", sum: o.sum, done: o.doneAll, rem: o.remain };
    if (o.dup) flags.dup++;
    if (o.over) { flags.done++; row.done = { v: o.doneAll, tone: "r" }; row.rem = { v: o.remain, tone: "r" }; row._tone = { pct: "r" }; }
    if (o.expired) { flags.exp++; row.due = { v: ru(o.due), tone: "a" }; }
    return row;
  };
  const groups = groupByResp(rows, r => r.o.remain || 0).map(g => ({ label: g.label, rows: g.rows.map(mk) }));
  return {
    key: "objects", sheet: "Реестр объектов", title: "Реестр действующих объектов",
    sub: "Объекты со статусом «В работе» на " + ru(D.today) + ". Группировка по руководителю проекта, внутри группы — по остатку по убыванию. Выполнено накопительно = выполнено до 01.01.2026 + КС-2 с начала 2026 года.",
    kpis: [
      { l: "Действующих объектов", v: String(rows.length), s: "без суммы договора: " + rows.filter(r => !r.o.sum).length, xl: { f: "count" } },
      { l: "Сумма договоров с ДС", v: mln(ts) + " руб", s: money(ts) + " руб", xl: { ref: "sum", fmt: "num" } },
      { l: "Выполнено накопительно", v: mln(td) + " руб", s: pct(ts ? td / ts : null, 1) + " от суммы договоров", xl: { ref: "done", fmt: "num" } },
      { l: "Остаток по договорам", v: mln(tr) + " руб", s: money(tr) + " руб", xl: { ref: "rem", fmt: "num" } }
    ],
    cols: [
      { k: "i", h: "№", w: 9, x: 5, t: "int" }, { k: "name", h: "Объект", w: 62, x: 46, t: "name" },
      { k: "resp", h: "Руководитель проекта", w: 26, x: 18, t: "txt" }, { k: "pto", h: "Специалист ПТО", w: 29, x: 18, t: "txt" },
      { k: "contract", h: "№ договора", w: 33, x: 30, t: "txt" }, { k: "due", h: "Срок по договору", w: 20, x: 12, t: "txt" },
      { k: "sum", h: "Сумма договора, руб", w: 28, x: 16, t: "num", sum: true }, { k: "done", h: "Выполнено накопительно, руб", w: 28, x: 16, t: "num", sum: true },
      { k: "pct", h: "% выполн.", w: 15, x: 10, t: "pct1", ratio: ["done", "sum"] }, { k: "rem", h: "Остаток, руб", w: 23, x: 16, t: "num", sum: true }
    ],
    groups, empty: rows.length ? "" : "Данных нет: действующих объектов не найдено", unit: ["объект", "объекта", "объектов"], spanTo: "due",
    flags: flagText(flags), note: "Остаток = сумма договора с ДС − выполнено накопительно. Отрицательный остаток не исправляется и выделен красным."
  };
}

function secKs(D, fm) {
  const rows = D.ks.filter(k => k.month === fm).sort((a, b) => (a.date || "9999") < (b.date || "9999") ? -1 : (a.date || "9999") > (b.date || "9999") ? 1 : String(a.obj).localeCompare(String(b.obj), "ru"));
  const t2 = rows.reduce((s, k) => s + num(k.ks2), 0), t3 = rows.reduce((s, k) => s + num(k.ks3), 0);
  const flags = { ks: 0, k3: 0, dup: 0 };
  const list = rows.map(k => {
    const o = D.byName[keyName(k.obj)];
    const row = { date: k.date ? ru(k.date) : "—", obj: k.obj || "—", num: k.num || k.name || "—", ks2: numOrNull(k.ks2), ks3: numOrNull(k.ks3),
      agr: { v: k.agr || "—", tone: tone(k.agr) }, sign: { v: k.sign || "—", tone: tone(k.sign) }, pay: { v: k.pay || "—", tone: tone(k.pay) }, pd: k.payDate ? ru(k.payDate) : "—" };
    if (!o) { flags.ks++; row.obj = { v: (k.obj || "—") + " (нет в справочнике)", tone: "a" }; }
    else if (D.cnt[keyName(k.obj)] > 1) { flags.dup++; row.obj = { v: k.obj + " (дубль)", tone: "a" }; }
    if (has(k.ks2) && has(k.ks3) && num(k.ks3) > num(k.ks2) + 0.5) { flags.k3++; row.ks3 = { v: num(k.ks3), tone: "r" }; }
    return row;
  });
  const objs = new Set(rows.map(k => keyName(k.obj))).size;
  return {
    key: "ks", sheet: "Журнал КС", title: "Журнал КС-2 / КС-3 за " + mname(fm), sub: "Акты с отчётным месяцем " + mdot(fm) + ", по дате КС.",
    kpis: [
      { l: "Актов КС за месяц", v: String(rows.length), s: "объектов: " + objs, xl: { f: "count" } },
      { l: "Выполнение КС-2", v: mln(t2) + " руб", s: money(t2) + " руб", xl: { ref: "ks2", fmt: "num" } },
      { l: "К оплате КС-3", v: mln(t3) + " руб", s: money(t3) + " руб", xl: { ref: "ks3", fmt: "num" } },
      { l: "Согласовано / подписано / оплачено", v: rows.filter(k => k.agr === "Согласована").length + " / " + rows.filter(k => k.sign === "Подписана").length + " / " + rows.filter(k => k.pay === "Оплачена").length, s: "из " + rows.length + " " + plural(rows.length, "акта", "актов", "актов") }
    ],
    cols: [
      { k: "i", h: "№", w: 9, x: 5, t: "int" }, { k: "date", h: "Дата КС", w: 20, x: 11, t: "txt" }, { k: "obj", h: "Объект", w: 50, x: 40, t: "name" },
      { k: "num", h: "№ КС / описание", w: 50, x: 40, t: "name" }, { k: "ks2", h: "Выполнение КС-2, руб", w: 28, x: 16, t: "num", sum: true },
      { k: "ks3", h: "К оплате КС-3, руб", w: 28, x: 16, t: "num", sum: true }, { k: "agr", h: "Согласование", w: 23, x: 15, t: "txt" },
      { k: "sign", h: "Подписание", w: 22, x: 14, t: "txt" }, { k: "pay", h: "Оплата", w: 20, x: 13, t: "txt" }, { k: "pd", h: "Дата оплаты", w: 23, x: 11, t: "txt" }
    ],
    rows: list, empty: rows.length ? "" : "Данных нет: актов КС за " + mname(fm) + " в журнале нет", unit: ["акт", "акта", "актов"], spanTo: "num",
    flags: flagText(flags)
  };
}

function secGar(D) {
  const rows = D.gar.slice().sort((a, b) => (normDate(a.due) || "9999") < (normDate(b.due) || "9999") ? -1 : 1);
  const paid = g => String(g.status || g.st || "") === "Оплачена";
  const tot = rows.reduce((s, g) => s + num(g.sum), 0), unpaid = rows.filter(g => !paid(g)).reduce((s, g) => s + num(g.sum), 0);
  const overdue = rows.filter(g => !paid(g) && normDate(g.due) && normDate(g.due) < D.today);
  const list = rows.map(g => {
    const st = g.status || g.st || "", due = normDate(g.due);
    return { obj: g.obj || "—", party: g.party || g.cp || "—", due: due ? (!paid(g) && due < D.today ? { v: ru(due), tone: "r" } : ru(due)) : "—", sum: numOrNull(g.sum), st: { v: st || "—", tone: tone(st) }, note: g.note || "—" };
  });
  return {
    key: "gar", sheet: "Гарантийные удержания", title: "Гарантийные удержания", sub: "Реестр гарантийных удержаний по объектам на " + ru(D.today) + ". Красным выделен истёкший срок возврата по неоплаченным удержаниям.",
    kpis: [
      { l: "Записей ГУ", v: String(rows.length), s: "объектов: " + new Set(rows.map(g => keyName(g.obj))).size, xl: { f: "count" } },
      { l: "Сумма ГУ", v: mln(tot) + " руб", s: money(tot) + " руб", xl: { ref: "sum", fmt: "num" } },
      { l: "Не оплачено полностью", v: String(rows.filter(g => !paid(g)).length), s: mln(unpaid) + " руб" },
      { l: "Срок возврата истёк", v: String(overdue.length), s: mln(overdue.reduce((s, g) => s + num(g.sum), 0)) + " руб" }
    ],
    cols: [
      { k: "i", h: "№", w: 9, x: 5, t: "int" }, { k: "obj", h: "Объект", w: 62, x: 30, t: "name" }, { k: "party", h: "Контрагент", w: 36, x: 16, t: "txt" },
      { k: "due", h: "Срок возврата", w: 26, x: 12, t: "txt" }, { k: "sum", h: "Сумма ГУ, руб", w: 32, x: 16, t: "num", sum: true },
      { k: "st", h: "Статус оплаты", w: 28, x: 14, t: "txt" }, { k: "note", h: "Примечание", w: 80, x: 40, t: "name" }
    ],
    rows: list, empty: rows.length ? "" : "Данных нет — гарантийных удержаний в таблице нет" + (D.scope ? " (или они недоступны для вашей роли)" : ""), unit: ["запись", "записи", "записей"], spanTo: "due"
  };
}

function secPays(D, fm) {
  const rows = D.pays.filter(p => normMonth(p.date) === fm).sort((a, b) => normDate(a.date) < normDate(b.date) ? -1 : 1);
  const tot = rows.reduce((s, p) => s + num(p.sum), 0);
  const flags = { ks: 0 };
  const list = rows.map(p => {
    const row = { date: p.date ? ru(p.date) : "—", obj: p.obj || "—", sum: numOrNull(p.sum), kind: p.kind || "—", basis: p.basis || "—", note: p.note || "—" };
    if (p.obj && !D.byName[keyName(p.obj)]) { flags.ks++; row.obj = { v: p.obj + " (нет в справочнике)", tone: "a" }; }
    return row;
  });
  return {
    key: "pays", sheet: "Поступления", title: "Поступления за " + mname(fm), sub: "Поступления денежных средств по объектам с датой поступления в " + MONTHS_PREP[+fm.slice(5, 7) - 1] + " " + fm.slice(0, 4) + " года.",
    kpis: [
      { l: "Поступлений", v: String(rows.length), s: "объектов: " + new Set(rows.map(p => keyName(p.obj))).size, xl: { f: "count" } },
      { l: "Сумма поступлений", v: mln(tot) + " руб", s: money(tot) + " руб", xl: { ref: "sum", fmt: "num" } },
      { l: "Всего записей в реестре", v: String(D.pays.length), s: "за все месяцы" }
    ],
    cols: [
      { k: "i", h: "№", w: 9, x: 5, t: "int" }, { k: "date", h: "Дата поступления", w: 30, x: 14, t: "txt" }, { k: "obj", h: "Объект", w: 70, x: 36, t: "name" },
      { k: "sum", h: "Сумма, руб", w: 34, x: 16, t: "num", sum: true }, { k: "kind", h: "Вид поступления", w: 38, x: 18, t: "txt" },
      { k: "basis", h: "№ КС / основание", w: 40, x: 20, t: "txt" }, { k: "note", h: "Примечание", w: 52, x: 30, t: "name" }
    ],
    rows: list, unit: ["поступление", "поступления", "поступлений"], spanTo: "obj",
    empty: rows.length ? "" : "Данных нет — поступлений за " + mname(fm) + " не внесено" + (D.pays.length ? "" : " (реестр поступлений пока пуст)"),
    flags: flags.ks ? "Расхождения в данных (показаны как есть, выделены цветом): поступления по объекту не из справочника — " + flags.ks + "." : ""
  };
}

// ---------- расчёт строк таблицы (общий для PDF и Excel)
function cellV(x) { return x && typeof x === "object" && "v" in x ? x.v : x; }
function cellTone(x) { return x && typeof x === "object" && "v" in x ? x.tone : null; }
function layoutRows(sec) {
  // → [{kind:'grp'|'row'|'sub'|'total'|'empty', label, vals:{k:v}, tones:{k:tone}, r0/r1 (для формул)}]
  const out = [], cols = sec.cols, sums = cols.filter(c => c.sum).map(c => c.k);
  let i = 0;
  const calc = (vals, tones, forSum) => {
    cols.forEach(c => {
      if (c.ratio) { const a = num(vals[c.ratio[0]]), b = vals[c.ratio[1]]; vals[c.k] = b !== null && b !== undefined && num(b) > 0 ? a / num(b) : null; }
      if (c.diff) vals[c.k] = num(vals[c.diff[0]]) - num(vals[c.diff[1]]);
    });
    return vals;
  };
  const addRow = r => {
    i++; const vals = { i }, tones = Object.assign({}, r._tone || {});
    cols.forEach(c => { if (c.k === "i") return; if (c.k in r) { vals[c.k] = cellV(r[c.k]); const t = cellTone(r[c.k]); if (t) tones[c.k] = t; } });
    calc(vals, tones); out.push({ kind: "row", vals, tones }); return vals;
  };
  const total = { };
  sums.forEach(k => total[k] = 0);
  let count = 0;
  if (sec.groups) {
    sec.groups.forEach(g => {
      out.push({ kind: "grp", label: g.label + " · " + g.rows.length + " " + plural(g.rows.length, ...sec.unit) });
      const sub = {}; sums.forEach(k => sub[k] = 0); const start = out.length;
      g.rows.forEach(r => { const v = addRow(r); sums.forEach(k => { sub[k] += num(v[k]); }); count++; });
      sums.forEach(k => total[k] += sub[k]);
      out.push({ kind: "sub", label: "Итого: " + g.label, vals: calc(Object.assign({}, sub)), tones: {}, from: start, to: out.length - 1 });
    });
  } else {
    (sec.rows || []).forEach(r => { const v = addRow(r); sums.forEach(k => { total[k] += num(v[k]); }); count++; });
  }
  if (!count) out.push({ kind: "empty", label: sec.empty || "Данных нет" });
  out.push({ kind: "total", label: "ВСЕГО: " + count + " " + plural(count, ...sec.unit), vals: calc(Object.assign({}, total)), tones: {} });
  return out;
}

// =====================================================================================  загрузка библиотек и шрифтов
const loading = {};
function loadScript(url, integrity) {
  return new Promise((res, rej) => {
    const s = document.createElement("script"); let done = false;
    const t = setTimeout(() => { if (!done) { done = true; s.remove(); rej(new Error("время ожидания истекло")); } }, 25000);
    s.src = url; s.async = true; s.crossOrigin = "anonymous"; if (integrity) s.integrity = integrity;
    s.onload = () => { if (done) return; done = true; clearTimeout(t); res(); };
    s.onerror = () => { if (done) return; done = true; clearTimeout(t); s.remove(); rej(new Error("не загрузилась")); };
    document.head.appendChild(s);
  });
}
function ensureLib(fmt) {
  const L = LIBS[fmt];
  if (L.ok()) return Promise.resolve();
  if (loading[fmt]) return loading[fmt];
  loading[fmt] = (async () => {
    let last = null;
    for (const u of L.urls) {
      try { await loadScript(u, L.integrity); if (L.ok()) return; last = new Error("файл загружен, но библиотека не определилась"); }
      catch (e) { last = e; }
    }
    throw new Error("Не удалось загрузить библиотеку " + L.name + " (" + (last && last.message || "нет связи") + "). Проверьте интернет и повторите.");
  })();
  loading[fmt].catch(() => { delete loading[fmt]; });
  return loading[fmt];
}
let fontsP = null;
function ab2b64(buf) {
  const b = new Uint8Array(buf), CH = 0x8000; let s = "";
  for (let i = 0; i < b.length; i += CH) s += String.fromCharCode.apply(null, b.subarray(i, i + CH));
  return btoa(s);
}
function ensureFonts() {
  if (fontsP) return fontsP;
  fontsP = (async () => {
    const vfs = {}, names = Object.keys(FONT_FILES);
    await Promise.all(names.map(async f => {
      let r;
      try { r = await fetch(SCRIPT_BASE + "fonts/" + f, { cache: "force-cache" }); } catch (e) { throw new Error("Не удалось загрузить шрифт " + f + ": нет связи."); }
      if (!r.ok) throw new Error("Не удалось загрузить шрифт " + f + " (" + r.status + "). Проверьте, что папка fonts лежит рядом с pto-export.js.");
      const buf = await r.arrayBuffer(); vfs[f] = ab2b64(buf);
      try { if (root.FontFace && document.fonts) { const ff = new FontFace(FONT_FILES[f], buf); await ff.load(); document.fonts.add(ff); } } catch (e) { /* только для замеров переноса строк */ }
    }));
    return vfs;
  })();
  fontsP.catch(() => { fontsP = null; });
  return fontsP;
}

// замер ширины текста — чтобы выровнять ячейки по вертикали (в pdfmake 0.2 нет вертикального выравнивания)
let mctx = null;
function measurer() {
  if (mctx !== null) return mctx;
  try { const cv = document.createElement("canvas"); mctx = cv.getContext("2d") || false; } catch (e) { mctx = false; }
  return mctx;
}
const AVG = { "PTOX Plex": 0.47, "PTOX Plex SB": 0.49, "PTOX Plex B": 0.5, "PTOX Mono": 0.6, "PTOX Mono SB": 0.6 };
function textW(s, face, size) {
  const c = measurer();
  if (c && document.fonts && document.fonts.check && document.fonts.check(size + "px \"" + face + "\"")) { c.font = size + "px \"" + face + "\""; return c.measureText(s).width; }
  return s.length * size * (AVG[face] || 0.5);
}
function lineCount(text, face, size, width) {
  if (!text) return 1;
  let lines = 0;
  String(text).split("\n").forEach(par => {
    const words = par.match(/[^\s\-\/]*[\s\-\/]*/g).filter(Boolean); let cur = 0, n = 1;
    words.forEach(w => {
      const ww = textW(w.replace(/\s+$/, ""), face, size), full = textW(w, face, size);
      if (cur > 0 && cur + ww > width) { n++; cur = 0; }
      if (ww > width) { n += Math.floor(ww / width); cur = ww % width; } else cur += full;
    });
    lines += n;
  });
  return lines;
}

// =====================================================================================  PDF
const MM = 72 / 25.4;
function fmtVal(c, v, row) {
  if (c.t === "num") return v === null || v === undefined ? "—" : (c.diff ? signed(v) : money(v));
  if (c.t === "pct" || c.t === "pct1") return v === null || v === undefined ? (row === "row" && c.pfx ? c.pfx : "—") : pct(v, c.t === "pct1" ? 1 : 0);
  if (c.t === "int") return v === undefined || v === null ? "" : String(v);
  return v === undefined || v === null || v === "" ? "—" : String(v);
}
function pdfKpis(kpis, width) {
  const n = kpis.length, gap = 4 * MM, w = (width - gap * (n - 1)) / n;
  return {
    columns: kpis.map(k => ({
      width: w,
      table: { widths: ["*"], body: [[{ stack: [
        { text: k.l, fontSize: 8, color: C.MUTED },
        { text: k.v, font: "Mono", bold: true, fontSize: 16, color: C.INK, margin: [0, 2, 0, 1] },
        { text: k.s || " ", fontSize: 7.8, color: C.MUTED }
      ] }]] },
      layout: { fillColor: () => C.G_PALE, hLineWidth: () => 0.6, vLineWidth: i => i === 0 ? 2.4 : 0.6, hLineColor: () => C.GRID, vLineColor: i => i === 0 ? C.G : C.GRID,
        paddingLeft: () => 11, paddingRight: () => 8, paddingTop: () => 6.5, paddingBottom: () => 6.5 }
    })),
    columnGap: gap
  };
}
function pdfSection(sec, width, first) {
  const cols = sec.cols, ws = cols.map(c => c.w * MM), rows = layoutRows(sec);
  const PADX = 3.2, PADY = 2.6, LW = 0.45;
  const avail = width - ws.length * 2 * PADX - (ws.length + 1) * LW;           // в pdfmake ширина столбца — без полей и линий
  const scale = avail / ws.reduce((a, b) => a + b, 0); for (let i = 0; i < ws.length; i++) ws[i] *= scale;
  const spanIdx = Math.max(1, cols.findIndex(c => c.k === sec.spanTo));
  const body = [];
  const vcenter = cells => {      // выравнивание по вертикали внутри строки
    const lc = cells.map((cl, j) => {
      if (!cl || cl._skip || cl.text === undefined) return 0;
      let w = 0; for (let q = j; q < j + (cl.colSpan || 1); q++) w += ws[q] + (q > j ? 2 * PADX + LW : 0);
      const face = cl.font === "Mono" ? (cl.bold ? "PTOX Mono SB" : "PTOX Mono") : cl.font === "PlexSB" ? "PTOX Plex SB" : (cl.bold ? "PTOX Plex B" : "PTOX Plex");
      cl._lines = lineCount(cl.text, face, cl.fontSize || 8.2, w + 0.8); cl._lh = (cl.fontSize || 8.2) * 1.3; return cl._lines * cl._lh;
    });
    const h = Math.max.apply(null, lc);
    cells.forEach((cl, j) => { if (cl && lc[j] && h - lc[j] > 0.5) cl.margin = [0, (h - lc[j]) / 2, 0, 0]; delete cl._lines; delete cl._lh; });
    return cells;
  };
  body.push(vcenter(cols.map(c => ({ text: c.h, font: "PlexSB", fontSize: 8, color: "#FFFFFF", alignment: "center", fillColor: C.G }))));
  rows.forEach((r, ri) => {
    const n = cols.length;
    if (r.kind === "grp") {
      const cells = [{ text: r.label, font: "PlexSB", fontSize: 8.6, color: C.G, fillColor: C.G_LIGHT, colSpan: n }];
      for (let j = 1; j < n; j++) cells.push({ _skip: true, text: "" });
      body.push(cells.map(x => (delete x._skip, x))); return;
    }
    if (r.kind === "empty") {
      const cells = [{ text: r.label, font: "PlexSB", fontSize: 10, color: C.MUTED, alignment: "center", colSpan: n, margin: [0, 18, 0, 18] }];
      for (let j = 1; j < n; j++) cells.push({ text: "" });
      body.push(cells); return;
    }
    const isRow = r.kind === "row", isTot = r.kind === "total", isSub = r.kind === "sub";
    const fill = isTot ? C.G : isSub ? C.G_PALE : null;
    const color = isTot ? "#FFFFFF" : C.INK;
    const cells = cols.map((c, j) => {
      let text, numeric = c.t === "num" || c.t === "pct" || c.t === "pct1";
      if (!isRow && j > 0 && j <= spanIdx) {
        if (j === 1) return { text: r.label, bold: true, color, fillColor: fill, colSpan: spanIdx };
        return { text: "" };
      }
      if (!isRow && (j === 0 || (!c.sum && !c.ratio && !c.diff))) return { text: "", fillColor: fill };
      const v = r.vals[c.k];
      text = fmtVal(c, v, r.kind);
      if (numeric && text === "вне плана") numeric = false;
      const cell = { text, color, fillColor: fill, alignment: numeric ? "right" : (c.t === "name" ? "left" : "center") };
      if (numeric) { cell.font = "Mono"; cell.fontSize = 7.8; }
      if (!isRow || c.bold) cell.bold = true;
      let t = r.tones && r.tones[c.k];
      if (t === "g+" || t === "r+") { cell.color = t === "g+" ? C.GRN : C.RED; t = null; }
      if (t && TONE[t]) { cell.color = TONE[t][0]; cell.fillColor = TONE[t][1]; }
      return cell;
    });
    body.push(vcenter(cells));
  });
  const story = [];
  story.push({ text: sec.title, font: "Plex", bold: true, fontSize: 14, color: C.INK, margin: [0, 0, 0, 2], pageBreak: first ? undefined : "before" });
  story.push({ text: sec.sub, fontSize: 8.6, color: C.MUTED, margin: [0, 0, 0, 8] });
  if (sec.kpis && sec.kpis.length) story.push(pdfKpis(sec.kpis, width));
  story.push({ text: "", margin: [0, 0, 0, 10] });
  story.push({
    table: { headerRows: 1, dontBreakRows: true, widths: ws, body },
    layout: { hLineWidth: () => 0.45, vLineWidth: () => 0.45, hLineColor: () => C.GRID, vLineColor: () => C.GRID,
      paddingLeft: () => PADX, paddingRight: () => PADX, paddingTop: () => PADY, paddingBottom: () => PADY }
  });
  if (sec.flags) story.push({ text: sec.flags, fontSize: 7.8, color: C.RED, margin: [0, 7, 0, 0] });
  if (sec.note) story.push({ text: sec.note, fontSize: 7.8, color: C.MUTED, margin: [0, sec.flags ? 3 : 7, 0, 0] });
  return story;
}
async function buildPdf(doc) {
  const vfs = await ensureFonts();
  const PW = 297 * MM, PH = 210 * MM, L = 12 * MM, W = PW - 2 * L;
  const content = []; doc.sections.forEach((s, i) => content.push(...pdfSection(s, W, i === 0)));
  const lw = 12 * MM * LOGO_W / LOGO_H;
  const dd = {
    pageSize: "A4", pageOrientation: "landscape", pageMargins: [L, 27 * MM, L, 15 * MM],
    info: { title: doc.title, author: COMPANY, subject: "Отчёт ПТО", creator: "pto-export.js " + VERSION, producer: COMPANY + " · Отчёт ПТО" },
    defaultStyle: { font: "Plex", fontSize: 8.2, color: C.INK },
    header: () => ({
      margin: [L, 9 * MM, L, 0],
      stack: [
        { columns: [
          { image: LOGO, width: lw, height: 12 * MM },
          { width: "*", margin: [5 * MM, 0.6 * MM, 0, 0], stack: [
            { text: doc.title, bold: true, fontSize: 13, color: C.INK },
            { text: doc.period, fontSize: 8.6, color: C.MUTED, margin: [0, 2.5, 0, 0] } ] },
          { width: "auto", stack: [
            { text: "Сформировано: " + doc.generated, fontSize: 8.2, color: C.MUTED, alignment: "right", margin: [0, 1.5 * MM, 0, 0] },
            doc.badge ? { table: { body: [[{ text: doc.badge, font: "PlexSB", fontSize: 8, color: C.AMB, fillColor: C.AMB_BG, margin: [3, 0, 3, 0] }]] },
              layout: { hLineColor: () => "#E2C27A", vLineColor: () => "#E2C27A", hLineWidth: () => 0.6, vLineWidth: () => 0.6 }, margin: [0, 3, 0, 0], alignment: "right" } : { text: "" } ] }
        ] },
        { canvas: [{ type: "line", x1: 0, y1: 0, x2: W, y2: 0, lineWidth: 1.4, lineColor: C.G }], absolutePosition: { x: L, y: 23.5 * MM } }
      ]
    }),
    footer: (cur, total) => ({
      margin: [L, 5 * MM, L, 0],
      stack: [
        { canvas: [{ type: "line", x1: 0, y1: 0, x2: W, y2: 0, lineWidth: 0.5, lineColor: C.GRID }] },
        { columns: [
          { text: COMPANY + " · Отчёт ПТО", width: "*" },
          { text: doc.user ? "Сформировал: " + doc.user : "", width: "*", alignment: "center" },
          { text: "Стр. " + cur + " из " + total, width: "*", alignment: "right" }
        ], fontSize: 7.8, color: C.MUTED, margin: [0, 2.6 * MM, 0, 0] }
      ]
    }),
    content
  };
  const fonts = {
    Plex: { normal: "IBMPlexSansCondensed-Regular.ttf", bold: "IBMPlexSansCondensed-Bold.ttf", italics: "IBMPlexSansCondensed-Regular.ttf", bolditalics: "IBMPlexSansCondensed-Bold.ttf" },
    PlexSB: { normal: "IBMPlexSansCondensed-SemiBold.ttf", bold: "IBMPlexSansCondensed-Bold.ttf", italics: "IBMPlexSansCondensed-SemiBold.ttf", bolditalics: "IBMPlexSansCondensed-Bold.ttf" },
    Mono: { normal: "IBMPlexMono-Regular.ttf", bold: "IBMPlexMono-SemiBold.ttf", italics: "IBMPlexMono-Regular.ttf", bolditalics: "IBMPlexMono-SemiBold.ttf" }
  };
  const pdf = root.pdfMake.createPdf(dd, null, fonts, vfs);
  return new Promise((res, rej) => {
    const t = setTimeout(() => rej(new Error("Не удалось сформировать PDF: превышено время ожидания.")), 120000);
    try { pdf.getBlob(b => { clearTimeout(t); res(b); }); } catch (e) { clearTimeout(t); rej(e); }
  });
}

// =====================================================================================  Excel
const XF = { base: "IBM Plex Sans Condensed", mono: "IBM Plex Mono" };
const argb = h => "FF" + h.replace("#", "").toUpperCase();
const THIN = { style: "thin", color: { argb: "FF9FB09A" } };
const BORDER = { top: THIN, left: THIN, bottom: THIN, right: THIN };
const CENTER = { horizontal: "center", vertical: "middle", wrapText: true };
const fillOf = h => ({ type: "pattern", pattern: "solid", fgColor: { argb: argb(h) } });
const colL = n => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const NUMF = "#,##0", PCTF = "0%", PCT1F = "0.0%", DEVF = "+#,##0;-#,##0;0";
function xlSheetName(s, used) {
  let n = s.replace(/[\\\/\?\*\[\]:]/g, " ").slice(0, 31), i = 2;
  while (used.has(n)) n = s.slice(0, 28) + " " + i++;
  used.add(n); return n;
}
function xlSection(wb, sec, doc, logoId, used) {
  const ws = wb.addWorksheet(xlSheetName(sec.sheet, used), { properties: { defaultRowHeight: 20 } });
  const cols = sec.cols, n = cols.length, last = colL(n), rows = layoutRows(sec);
  ws.views = [{ state: "frozen", xSplit: n > 6 ? 2 : 0, ySplit: 0, showGridLines: false }];
  // шапка
  let start = 1;
  if (logoId !== null) { ws.addImage(logoId, { tl: { col: 0.1, row: 0.15 }, ext: { width: Math.round(42 * LOGO_W / LOGO_H), height: 42 }, editAs: "oneCell" }); start = n > 4 ? 3 : 2; }
  const sl = colL(start);
  const head = (r, text, font, h) => { ws.mergeCells(sl + r + ":" + last + r); const c = ws.getCell(sl + r); c.value = text; c.font = font; c.alignment = { horizontal: "center", vertical: "middle" }; ws.getRow(r).height = h; };
  head(1, sec.title, { name: XF.base, size: 14, bold: true, color: { argb: argb(C.INK) } }, 24);
  head(2, doc.period + (doc.badge ? "   ·   " + doc.badge : ""), { name: XF.base, size: 10, color: { argb: argb(doc.badge ? C.AMB : C.MUTED) }, bold: !!doc.badge }, 18);
  head(3, COMPANY + " · Отчёт ПТО · Сформировано: " + doc.generated + (doc.user ? " · Сформировал: " + doc.user : ""), { name: XF.base, size: 9, color: { argb: argb(C.MUTED) } }, 16);
  let r = 5; const kpiRow = sec.kpis && sec.kpis.length ? r : null; if (kpiRow) r += 3;
  const hr = r;
  const widths = cols.map(c => Math.max(c.h.length * 0.55 + 4, Math.max.apply(null, c.h.split(/\s+/).map(w => w.length)) * 1.15 + 3));
  cols.forEach((c, j) => { const cell = ws.getCell(hr, j + 1); cell.value = c.h; cell.font = { name: XF.base, bold: true, size: 10, color: { argb: "FFFFFFFF" } }; cell.fill = fillOf(C.G); cell.alignment = CENTER; cell.border = BORDER; });
  ws.getRow(hr).height = 32;
  const first = hr + 1; r = first;
  const colIx = {}; cols.forEach((c, j) => colIx[c.k] = colL(j + 1));
  const sumF = (k, a, b) => "SUBTOTAL(9," + colIx[k] + a + ":" + colIx[k] + b + ")";
  const put = (rowNo, c, j, value, style) => {
    const cell = ws.getCell(rowNo, j + 1); cell.value = value; cell.border = BORDER; cell.alignment = CENTER;
    const isNum = c.t === "num" || c.t === "pct" || c.t === "pct1";
    const plain = value === null || value === undefined || typeof value === "number" || (value && value.formula);
    cell.font = { name: isNum && plain ? XF.mono : XF.base, size: 10, bold: !!style.bold, color: { argb: style.white ? "FFFFFFFF" : argb(C.INK) } };
    if (c.t === "num") cell.numFmt = c.diff ? DEVF : NUMF; else if (c.t === "pct") cell.numFmt = PCTF; else if (c.t === "pct1") cell.numFmt = PCT1F;
    if (style.fill) cell.fill = fillOf(style.fill);
    let t = style.tone;
    if (t === "g+" || t === "r+") { cell.font = Object.assign({}, cell.font, { color: { argb: argb(t === "g+" ? C.GRN : C.RED) } }); t = null; }
    if (t && TONE[t]) { cell.fill = fillOf(TONE[t][1]); cell.font = Object.assign({}, cell.font, { color: { argb: argb(TONE[t][0]) } }); }
    if (value !== null && value !== undefined && !(value && value.formula)) {
      const L = typeof value === "number" ? (c.t === "num" ? money(value).length + 2 : 6) : String(value).length;
      widths[j] = Math.max(widths[j], Math.min(L, c.x) * 1.12 + 3);
    }
  };
  const ratioF = (c, rr, res) => ({ formula: "IF(" + colIx[c.ratio[1]] + rr + ">0," + colIx[c.ratio[0]] + rr + "/" + colIx[c.ratio[1]] + rr + ",\"" + (c.pfx && res === "row" ? c.pfx : "") + "\")" });
  const spanIdx = Math.max(1, cols.findIndex(c => c.k === sec.spanTo));
  let groupStart = first, emptyRow = null; const subRows = [];
  rows.forEach(row => {
    if (row.kind === "grp") { groupStart = r; return; }        // в Excel группа — это подытог и уровень структуры
    if (row.kind === "empty") {
      cols.forEach((c, j) => put(r, c, j, null, {}));
      ws.mergeCells("A" + r + ":" + last + r); const cell = ws.getCell("A" + r); cell.value = row.label;
      cell.font = { name: XF.base, size: 11, bold: true, color: { argb: argb(C.MUTED) } }; ws.getRow(r).height = 30; emptyRow = r; r++; return;
    }
    const isRow = row.kind === "row", isTot = row.kind === "total";
    const style = isTot ? { fill: C.G, bold: true, white: true } : row.kind === "sub" ? { fill: C.G_LIGHT, bold: true } : {};
    const a = isTot ? first : groupStart, b = r - 1;
    cols.forEach((c, j) => {
      let v = isRow ? row.vals[c.k] : null, res = row.vals ? row.vals[c.k] : null;
      if (!isRow) {
        if (j === 1) v = row.label;
        else if (c.sum) v = { formula: sumF(c.k, a, Math.max(a, b)), result: res || 0 };
        else if (!c.ratio && !c.diff && j !== 0 && !(j > 1 && j <= spanIdx)) v = row.kind === "sub" && c.k === "resp" ? row.label.replace(/^Итого: /, "") : null;
      }
      if (c.ratio) v = Object.assign(ratioF(c, r, row.kind), { result: res === null || res === undefined ? (c.pfx && isRow ? c.pfx : "") : res });
      if (c.diff) v = { formula: colIx[c.diff[0]] + r + "-" + colIx[c.diff[1]] + r, result: res || 0 };
      if (isRow && c.t === "num" && (v === null || v === undefined)) v = null;
      put(r, c, j, v, Object.assign({}, style, { tone: isRow ? row.tones[c.k] : null }));
    });
    if (isRow && sec.groups) ws.getRow(r).outlineLevel = 1;
    if (row.kind === "sub") { subRows.push(r); groupStart = r + 1; }
    if (isTot && spanIdx > 1) ws.mergeCells("B" + r + ":" + colL(spanIdx) + r);
    ws.getRow(r).height = 20;
    if (isTot) sec._tr = r;
    r++;
  });
  const tr = sec._tr;
  ws.autoFilter = { from: { row: hr, column: 1 }, to: { row: Math.max(tr - 1, hr + 1), column: n } };
  ws.views = [{ state: "frozen", xSplit: n > 6 ? 2 : 0, ySplit: hr, topLeftCell: (n > 6 ? "C" : "A") + (hr + 1), activeCell: "A" + (hr + 1), showGridLines: false }];
  // ключевые цифры
  if (kpiRow) {
    const k = sec.kpis, span = Math.max(1, Math.floor(n / k.length));
    k.forEach((it, i) => {
      const c1 = 1 + i * span, c2 = i < k.length - 1 ? c1 + span - 1 : n, A = colL(c1), B = colL(c2);
      ws.mergeCells(A + kpiRow + ":" + B + kpiRow); ws.mergeCells(A + (kpiRow + 1) + ":" + B + (kpiRow + 1));
      let val = it.v, fmt = null;
      if (it.xl && it.xl.ref && colIx[it.xl.ref]) { val = { formula: colIx[it.xl.ref] + tr, result: sec._totals ? undefined : undefined }; fmt = it.xl.fmt === "pct" ? PCTF : NUMF; }
      else if (it.xl && it.xl.f === "count") { val = { formula: "SUBTOTAL(2,A" + first + ":A" + (tr - 1) + ")" }; fmt = "0"; }
      else if (it.xl && it.xl.countif && colIx[it.xl.countif[0]]) { val = { formula: "COUNTIF(" + colIx[it.xl.countif[0]] + first + ":" + colIx[it.xl.countif[0]] + (tr - 1) + ",\"" + it.xl.countif[1] + "\")" }; fmt = "0"; }
      if (val && val.formula) val.result = it.xlResult;
      const lc = ws.getCell(A + kpiRow), vc = ws.getCell(A + (kpiRow + 1));
      lc.value = it.l; vc.value = val;
      lc.font = { name: XF.base, size: 9, color: { argb: argb(C.MUTED) } }; vc.font = { name: XF.mono, size: 14, bold: true, color: { argb: argb(C.INK) } };
      if (fmt) vc.numFmt = fmt;
      for (let rr = kpiRow; rr <= kpiRow + 1; rr++) for (let cc = c1; cc <= c2; cc++) {
        const cell = ws.getCell(rr, cc); cell.fill = fillOf(C.G_PALE); cell.alignment = CENTER;
        cell.border = { left: cc === c1 ? { style: "medium", color: { argb: argb(C.G) } } : THIN, right: THIN, top: THIN, bottom: THIN };
      }
    });
    ws.getRow(kpiRow).height = 18; ws.getRow(kpiRow + 1).height = 26;
  }
  // ширины
  cols.forEach((c, j) => { const mn = c.t === "num" ? 18 : (c.t === "pct" || c.t === "pct1") ? 11 : 6; ws.getColumn(j + 1).width = Math.max(mn, Math.min(widths[j], c.x * 1.12 + 3)); });
  // примечания под таблицей
  let nr = tr + 2;
  [[sec.flags, C.RED], [sec.note, C.MUTED]].forEach(([t, col]) => {
    if (!t) return; ws.mergeCells("A" + nr + ":" + last + nr); const c = ws.getCell("A" + nr); c.value = t;
    c.font = { name: XF.base, size: 9, color: { argb: argb(col) } }; c.alignment = { horizontal: "left", vertical: "middle", wrapText: true }; ws.getRow(nr).height = 30; nr++;
  });
  // 1.1: не задаём outlineProperties — ExcelJS 4.4 пишет <outlinePr> после <pageSetUpPr>, Excel считает файл повреждённым.
  // Итоги под группой — поведение Excel по умолчанию. Уровень группировки указываем явно, иначе строки помечаются «свёрнутыми».
  if (sec.groups) ws.properties.outlineLevelRow = 1;
  // печать
  ws.pageSetup = { paperSize: 9, orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true,
    margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.75, header: 0.3, footer: 0.3 }, printTitlesRow: hr + ":" + hr };
  ws.headerFooter = { oddFooter: "&L" + COMPANY + " · Отчёт ПТО" + (doc.user ? "&CСформировал: " + doc.user.replace(/&/g, "&&") : "") + "&RСтр. &P из &N" };
  return ws;
}
async function buildXlsx(doc) {
  const wb = new root.ExcelJS.Workbook();
  wb.creator = COMPANY; wb.title = doc.title; wb.subject = "Отчёт ПТО"; wb.created = new Date();
  wb.calcProperties = { fullCalcOnLoad: true };
  let logoId = null; try { logoId = wb.addImage({ base64: LOGO, extension: "jpeg" }); } catch (e) {}
  const used = new Set();
  doc.sections.forEach(s => { kpiResults(s); xlSection(wb, s, doc, logoId, used); });
  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
function kpiResults(sec) {          // значения формул ключевых цифр — чтобы просмотр на iPhone (без пересчёта) показывал числа
  const rows = layoutRows(sec), tot = rows[rows.length - 1].vals || {}, nRows = rows.filter(r => r.kind === "row");
  (sec.kpis || []).forEach(k => {
    if (!k.xl) return;
    if (k.xl.ref) k.xlResult = tot[k.xl.ref] === null || tot[k.xl.ref] === undefined ? "" : tot[k.xl.ref];
    else if (k.xl.f === "count") k.xlResult = nRows.length;
    else if (k.xl.countif) k.xlResult = nRows.filter(r => r.vals[k.xl.countif[0]] === k.xl.countif[1]).length;
  });
}

// =====================================================================================  сборка документа
function makeDoc(o) {
  const user = typeof o.user === "string" ? { name: o.user } : (o.user || {});
  const D = prepare(o.raw, { today: o.today, scope: o.scope, role: user.role, serverFiltered: o.serverFiltered });
  const kind = o.kind;
  if (!KINDS[kind]) throw new Error("Неизвестный вид выгрузки: " + kind + ". Допустимо: " + Object.keys(KINDS).join(", ") + ".");
  const chkM = (m, what) => { if (m && !/^\d{4}-(0[1-9]|1[0-2])$/.test(m)) throw new Error("Месяц " + what + " указан неверно: «" + m + "». Нужен формат ГГГГ-ММ."); return m; };
  const month = chkM(o.month ? normMonth(o.month) || o.month : "", "выгрузки");
  const pm = chkM(o.planMonth ? normMonth(o.planMonth) || o.planMonth : "", "планов") || (kind === "plan" ? month : "") || D.nextMonth;
  const fm = (kind === "plan" ? "" : month) || D.lastKs;
  const scopeTxt = D.scope ? "объекты: выбранные (" + D.objects.length + ")" : "объекты: весь отдел";
  const asof = "данные на " + ru(D.today);
  const onlyA = !!o.onlyApproved;
  let sections, title, period, file;
  switch (kind) {
    case "plan": sections = [secPlans(D, pm, onlyA)]; title = "Отчёт ПТО · Планы на " + mname(pm); period = "План на " + mname(pm) + (onlyA ? " · только согласованные" : "") + " · " + scopeTxt + " · " + asof; file = "plany_" + mfile(pm); break;
    case "planfact": sections = [secPlanFact(D, fm)]; title = "Отчёт ПТО · План-факт за " + mname(fm); period = "Период: " + mname(fm) + " · " + scopeTxt + " · " + asof; file = "plan-fakt_" + mfile(fm); break;
    case "objects": sections = [secObjects(D)]; title = "Отчёт ПТО · Реестр действующих объектов"; period = "На " + ru(D.today) + " · " + scopeTxt; file = "reestr_obektov_" + D.today.split("-").reverse().join("_"); break;
    case "ks": sections = [secKs(D, fm)]; title = "Отчёт ПТО · Журнал КС за " + mname(fm); period = "Отчётный месяц: " + mname(fm) + " · " + scopeTxt + " · " + asof; file = "zhurnal_ks_" + mfile(fm); break;
    case "gar": sections = [secGar(D)]; title = "Отчёт ПТО · Гарантийные удержания"; period = "На " + ru(D.today) + " · " + scopeTxt; file = "garantii_" + D.today.split("-").reverse().join("_"); break;
    case "pays": sections = [secPays(D, fm)]; title = "Отчёт ПТО · Поступления за " + mname(fm); period = "Период: " + mname(fm) + " · " + scopeTxt + " · " + asof; file = "postupleniya_" + mfile(fm); break;
    case "full": sections = [secPlans(D, pm, onlyA), secPlanFact(D, fm), secObjects(D), secKs(D, fm), secGar(D), secPays(D, fm)];
      title = "Отчёт ПТО · Полный отчёт"; period = "Планы: " + mname(pm) + (onlyA ? " (согласованные)" : "") + " · план-факт, КС и поступления: " + mname(fm) + " · " + scopeTxt + " · " + asof; file = "otchet_pto_polnyi_" + mfile(fm); break;
  }
  return { kind, sections, title, period, file, user: String(user.name || user.fio || "").trim(), generated: msk(o.now ? new Date(o.now) : new Date()).text, badge: o.badge || "", D, pm, fm };
}

// =====================================================================================  отдача файла
const isIOS = () => /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
const isStandalone = () => navigator.standalone === true || (root.matchMedia && (matchMedia("(display-mode: standalone)").matches || matchMedia("(display-mode: fullscreen)").matches));
function preOpen() {               // вызывается синхронно в обработчике нажатия — иначе Safari заблокирует новую вкладку
  let w = null;
  try {
    w = root.open("", "_blank");
    if (w && w.document) {
      w.document.write('<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Отчёт ПТО</title>' +
        '<body style="font:16px -apple-system,system-ui,sans-serif;color:#1E2A1B;display:flex;align-items:center;justify-content:center;height:90vh;margin:0">Формирую документ…</body>');
      w.document.close();
    }
  } catch (e) { w = null; }
  return w;
}
function saveDownload(blob, filename) {
  const url = URL.createObjectURL(blob), a = document.createElement("a");
  a.href = url; a.download = filename; a.rel = "noopener"; a.style.display = "none";
  document.body.appendChild(a); a.click();
  setTimeout(() => { a.remove(); URL.revokeObjectURL(url); }, 60000);
}
function sheet(blob, filename, mime, note) {      // панель «Файл готов» — даёт новое нажатие для «Поделиться»
  const old = document.getElementById("ptox-sheet"); if (old) old.remove();
  const url = URL.createObjectURL(blob);
  const wrap = document.createElement("div"); wrap.id = "ptox-sheet";
  wrap.setAttribute("role", "dialog"); wrap.setAttribute("aria-label", "Файл готов");
  wrap.style.cssText = "position:fixed;inset:0;z-index:2147483000;background:rgba(20,30,18,.45);display:flex;align-items:flex-end;justify-content:center;font:15px -apple-system,system-ui,sans-serif";
  const box = document.createElement("div");
  box.style.cssText = "background:#fff;color:#1E2A1B;width:100%;max-width:480px;border-radius:14px 14px 0 0;padding:18px 18px calc(18px + env(safe-area-inset-bottom));box-shadow:0 -4px 24px rgba(0,0,0,.2)";
  const h = document.createElement("div"); h.textContent = "Файл готов"; h.style.cssText = "font-weight:700;font-size:17px;margin-bottom:4px";
  const p = document.createElement("div"); p.textContent = filename + " · " + Math.max(1, Math.round(blob.size / 1024)) + " КБ"; p.style.cssText = "color:#5E6B5A;font-size:13px;margin-bottom:14px;word-break:break-all";
  box.appendChild(h); box.appendChild(p);
  const btn = (text, primary, fn) => { const b = document.createElement("button"); b.type = "button"; b.textContent = text;
    b.style.cssText = "display:block;width:100%;margin:0 0 8px;padding:13px;border-radius:10px;font:600 16px -apple-system,system-ui,sans-serif;border:1px solid " + BRAND + ";" + (primary ? "background:" + BRAND + ";color:#fff" : "background:#fff;color:" + BRAND);
    b.onclick = fn; box.appendChild(b); return b; };
  const close = () => { wrap.remove(); setTimeout(() => URL.revokeObjectURL(url), 60000); };
  let file = null; try { file = new File([blob], filename, { type: mime }); } catch (e) {}
  if (file && navigator.canShare && navigator.canShare({ files: [file] })) {
    btn("Поделиться / Сохранить в Файлы", true, async () => {
      try { await navigator.share({ files: [file], title: filename }); close(); }
      catch (e) { if (e && e.name === "AbortError") return; msg.textContent = "Не удалось открыть меню «Поделиться». Нажмите «Открыть файл»."; }
    });
  }
  const a = document.createElement("a"); a.href = url; a.target = "_blank"; a.rel = "noopener"; a.download = filename; a.textContent = "Открыть файл";
  a.style.cssText = "display:block;text-align:center;padding:13px;border-radius:10px;font:600 16px -apple-system,system-ui,sans-serif;border:1px solid " + BRAND + ";color:" + BRAND + ";text-decoration:none;margin-bottom:8px";
  box.appendChild(a);
  btn("Закрыть", false, close).style.borderColor = "#B9C6B4";
  const msg = document.createElement("div"); msg.style.cssText = "color:#8A5A00;font-size:13px;min-height:1em"; msg.textContent = note || ""; box.appendChild(msg);
  wrap.onclick = e => { if (e.target === wrap) close(); };
  wrap.appendChild(box); document.body.appendChild(wrap);
  return "sheet";
}
function deliver(blob, filename, mime, win) {
  if (isIOS()) {
    if (win && !win.closed) {
      try { const url = URL.createObjectURL(blob); win.location.href = url; setTimeout(() => URL.revokeObjectURL(url), 120000); return "tab"; }
      catch (e) { try { win.close(); } catch (x) {} }
    }
    return sheet(blob, filename, mime);
  }
  saveDownload(blob, filename); return "download";
}

// =====================================================================================  API
let current = null;
function setBusy(b) { api.busy = b; try { root.dispatchEvent(new CustomEvent("ptoexport:state", { detail: { busy: b } })); } catch (e) {} }
function run(opts) {
  if (current) return current;
  opts = Object.assign({}, opts || {});
  const format = String(opts.format || "pdf").toLowerCase() === "xlsx" || String(opts.format).toLowerCase() === "excel" ? "xlsx" : String(opts.format || "pdf").toLowerCase();
  const wantDownload = opts.download !== false;
  let win = null;
  // iPhone/iPad в Safari: вкладку открываем сразу, пока действует нажатие; в приложении с экрана «Домой» — панель «Файл готов»
  if (wantDownload && isIOS() && !isStandalone() && opts.newTab !== false) win = preOpen();
  setBusy(true);
  current = (async () => {
    try {
      if (format !== "pdf" && format !== "xlsx") throw new Error("Неизвестный формат: " + opts.format + ". Допустимо: pdf, xlsx.");
      if (!opts.raw) opts.raw = root.RAW;
      const doc = makeDoc(opts);
      await ensureLib(format);
      const t0 = Date.now();
      const blob = format === "pdf" ? await buildPdf(doc) : await buildXlsx(doc);
      api.lastMs = Date.now() - t0;
      const filename = doc.file + "." + format, mime = format === "pdf" ? "application/pdf" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
      const typed = blob.type === mime ? blob : new Blob([blob], { type: mime });
      let how = "none";
      if (wantDownload) how = deliver(typed, filename, mime, win);
      return { filename, mime, blob: typed, size: typed.size, delivered: how, month: doc.kind === "plan" ? doc.pm : doc.fm, planMonth: doc.pm };
    } catch (e) {
      if (win) try { win.close(); } catch (x) {}
      const err = e instanceof Error ? e : new Error(String(e));
      if (!/[а-яё]/i.test(err.message)) err.message = "Не удалось сформировать файл: " + err.message;
      throw err;
    } finally { current = null; setBusy(false); }
  })();
  return current;
}
function defaultMonth(kind, raw, today) {
  const D = prepare(raw || root.RAW || {}, { today });
  return kind === "plan" ? D.nextMonth : D.lastKs;
}
function preload(format) { return format ? ensureLib(format === "xlsx" ? "xlsx" : "pdf").then(() => format === "xlsx" ? null : ensureFonts()) : Promise.all([ensureLib("pdf"), ensureLib("xlsx"), ensureFonts()]); }

const api = { version: VERSION, run, KINDS, defaultMonth, preload, busy: false, _model: (raw, o) => { const d = makeDoc(Object.assign({ raw }, o)); return { title: d.title, period: d.period, file: d.file, sections: d.sections.map(s => ({ key: s.key, title: s.title, kpis: s.kpis, flags: s.flags, empty: s.empty, rows: layoutRows(s) })) }; } };
root.PTOExport = api;
})(typeof window !== "undefined" ? window : this);
