/* ------------------------------------------------------------------ */
/*  Base de notas no próprio site                                      */
/*                                                                      */
/*  Substitui a planilha Controle_de_Baixas (Power Query):              */
/*   - cada relatório mensal (Baixas MM.AA.xlsx, aba HBMDM) enviado     */
/*     fica guardado no banco, como se fosse a pasta da rede;           */
/*   - reenviar um arquivo com o mesmo nome substitui a versão antiga;  */
/*   - o relatório de veículos fica guardado à parte e define a         */
/*     transportadora/motorista de cada placa;                         */
/*   - a cada atualização, o site junta tudo (uma linha por NF),        */
/*     calcula SLA/prazo/mês e regrava o resumo que o painel lê.        */
/* ------------------------------------------------------------------ */
import * as XLSX from "xlsx";
import { buildXlsx } from "./xlsxWriter";
import { storage } from "./storage";

export const KEYS = {
  summary: "baixas-summary",
  files: "baixas-files",
  veiculos: "baixas-veiculos",
  filePart: (id, part) => `baixas-file:${id}:${part}`,
};

const PART_ROWS = 15000; // linhas por pedaço gravado no banco
const MONTHS_PT = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];

/* ----------------------------- utilidades ----------------------------- */
export function normKey(s) {
  return (s ?? "").toString().normalize("NFKD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");
}
export function normPlaca(p) {
  return (p ?? "").toString().trim().toUpperCase().replace(/\s+/g, "");
}
function fileIdFromName(name) {
  return normKey(name.replace(/\.(xlsx|xlsm|xls|csv)$/i, "")) || "arquivo";
}

// Datas viram "minutos ingênuos" (horário local tratado como UTC), igual ao Excel,
// sem depender do fuso do navegador. Arredonda para baixo para não "virar o dia".
export function toNaiveMin(v) {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "number") {
    if (!isFinite(v) || v <= 0) return null;
    return Math.floor((v - 25569) * 1440 + 1e-6);
  }
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return null;
    return Math.floor(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate(), v.getHours(), v.getMinutes()) / 60000);
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) {
    let y = +m[3]; if (y < 100) y += 2000;
    return Math.floor(Date.UTC(y, +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0)) / 60000);
  }
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/);
  if (m) return Math.floor(Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0)) / 60000);
  return null;
}
export function nowNaiveMin() {
  return toNaiveMin(new Date());
}
function naiveToLocalDate(min) {
  if (min === null || min === undefined) return null;
  const d = new Date(min * 60000);
  return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes());
}
function monthLabel(min) {
  if (min === null || min === undefined) return null;
  const d = new Date(min * 60000);
  return `${MONTHS_PT[d.getUTCMonth()]}/${d.getUTCFullYear()}`;
}
function num(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return v;
  const s = String(v).trim();
  const n = Number(s.includes(",") ? s.replace(/\./g, "").replace(",", ".") : s);
  return isFinite(n) ? n : 0;
}
function cleanNf(v) {
  if (v === null || v === undefined) return null;
  const s = String(v).trim();
  if (!s) return null;
  return /^\d+$/.test(s) ? Number(s) : s;
}

/* ----------------------------- compressão ----------------------------- */
// Os relatórios são guardados compactados (gzip + base64): ~6x menores.
async function packValue(obj) {
  const json = JSON.stringify(obj);
  if (typeof CompressionStream === "undefined") return "raw:" + json;
  const stream = new Blob([json]).stream().pipeThrough(new CompressionStream("gzip"));
  const bytes = new Uint8Array(await new Response(stream).arrayBuffer());
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return "gz:" + btoa(bin);
}
async function unpackValue(str) {
  if (str.startsWith("raw:")) return JSON.parse(str.slice(4));
  if (!str.startsWith("gz:")) return JSON.parse(str);
  const bin = atob(str.slice(3));
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("gzip"));
  return JSON.parse(await new Response(stream).text());
}

async function mustSet(key, value) {
  const r = await storage.set(key, value);
  if (!r) throw new Error("O servidor não confirmou a gravação. Nada foi perdido — tente novamente.");
}
async function getJSON(key) {
  const r = await storage.get(key);
  return r && r.value ? JSON.parse(r.value) : null;
}

/* ------------------------ leitura dos relatórios ------------------------ */
// Colunas da aba HBMDM que o painel usa (nomes comparados sem acento/espaço).
const REPORT_COLS = {
  nf: "notafiscal",
  rota: "rota",
  dataRota: "datarota",
  dataEntrega: "dataentregarealizada",
  situacao: "situacaodaentrega",
  placa: "placa",
  cliente: "nomedocliente",
  valor: "valorvenda",
  peso: "peso",
};
// Colunas extras (opcionais) usadas só na planilha Status Atual baixada pelo site.
const EXTRA_COLS = {
  pedido: ["pedido"],
  entregador: ["nomedoentregador"],
  dataDevolucao: ["datadevolucao"],
  motivo: ["descricaomotivo", "motivodevolucao"],
};
// Ordem dos campos de cada nota guardada:
// [nf, rota, dataRota, dataEntrega, situação(índice), placa, cliente, valor, peso, pedido, entregador, dataDevolução, motivo]

function findHeaderRow(aoa, required) {
  for (let i = 0; i < Math.min(aoa.length, 10); i++) {
    const keys = (aoa[i] || []).map(normKey);
    if (required.every((k) => keys.includes(k))) return { index: i, keys };
  }
  return null;
}

export async function parseReportFile(file) {
  const buf = await file.arrayBuffer();
  const book = XLSX.read(buf, { type: "array", bookSheets: true });
  const names = book.SheetNames || [];
  if (names.some((n) => normKey(n) === "statusatual") && !names.some((n) => normKey(n) === "hbmdm")) {
    throw new Error(`"${file.name}" é a planilha consolidada. Envie os relatórios mensais da pasta (Baixas MM.AA.xlsx).`);
  }
  const ordered = [...names.filter((n) => normKey(n) === "hbmdm"), ...names.filter((n) => normKey(n) !== "hbmdm")];
  const required = [REPORT_COLS.nf, REPORT_COLS.situacao, REPORT_COLS.dataRota];

  for (const sheetName of ordered) {
    const wb = XLSX.read(buf, { type: "array", sheets: [sheetName], cellDates: false });
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
    const hdr = findHeaderRow(aoa, required);
    if (!hdr) continue;
    const idx = {};
    for (const [field, key] of Object.entries(REPORT_COLS)) idx[field] = hdr.keys.indexOf(key);
    for (const [field, keys] of Object.entries(EXTRA_COLS)) {
      idx[field] = -1;
      for (const k of keys) { const i = hdr.keys.indexOf(k); if (i >= 0) { idx[field] = i; break; } }
    }
    const txt = (i, r) => (i >= 0 && r[i] !== null && r[i] !== undefined ? String(r[i]).trim() || null : null);

    const sits = [];
    const sitIndex = new Map();
    const rows = [];
    let minRota = null, maxRota = null;
    for (let i = hdr.index + 1; i < aoa.length; i++) {
      const r = aoa[i];
      if (!r) continue;
      const nf = cleanNf(r[idx.nf]);
      if (nf === null) continue;
      const sit = (r[idx.situacao] ?? "").toString().trim() || "Não informado";
      if (!sitIndex.has(sit)) { sitIndex.set(sit, sits.length); sits.push(sit); }
      const rotaMin = toNaiveMin(r[idx.dataRota]);
      if (rotaMin !== null) {
        if (minRota === null || rotaMin < minRota) minRota = rotaMin;
        if (maxRota === null || rotaMin > maxRota) maxRota = rotaMin;
      }
      rows.push([
        nf,
        idx.rota >= 0 ? r[idx.rota] ?? null : null,
        rotaMin,
        idx.dataEntrega >= 0 ? toNaiveMin(r[idx.dataEntrega]) : null,
        sitIndex.get(sit),
        idx.placa >= 0 ? (r[idx.placa] ?? "").toString().trim() : "",
        idx.cliente >= 0 ? (r[idx.cliente] ?? "").toString().trim() : "",
        idx.valor >= 0 ? num(r[idx.valor]) : 0,
        idx.peso >= 0 ? num(r[idx.peso]) : 0,
        cleanNf(r[idx.pedido] ?? null),
        txt(idx.entregador, r),
        idx.dataDevolucao >= 0 ? toNaiveMin(r[idx.dataDevolucao]) : null,
        txt(idx.motivo, r),
      ]);
    }
    if (!rows.length) throw new Error(`"${file.name}": a aba ${sheetName} não tem notas.`);
    return { name: file.name, id: fileIdFromName(file.name), sheet: sheetName, sits, rows, minRota, maxRota };
  }
  throw new Error(`"${file.name}" não parece um relatório de baixas: não achei as colunas Nota Fiscal, Data Rota e Situação da entrega (aba HBMDM).`);
}

export async function parseVehiclesFile(file) {
  const buf = await file.arrayBuffer();
  const book = XLSX.read(buf, { type: "array", bookSheets: true });
  const names = book.SheetNames || [];
  const ordered = [...names.filter((n) => normKey(n).startsWith("veiculo")), ...names.filter((n) => !normKey(n).startsWith("veiculo"))];
  for (const sheetName of ordered) {
    const wb = XLSX.read(buf, { type: "array", sheets: [sheetName] });
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, blankrows: false });
    const hdr = findHeaderRow(aoa, ["placa", "transportadora"]);
    if (!hdr) continue;
    const iPlaca = hdr.keys.indexOf("placa");
    const iTransp = hdr.keys.indexOf("transportadora");
    const iMot = hdr.keys.indexOf("motorista");
    const iTipo = hdr.keys.findIndex((k) => k === "tipoveiculo");
    const seen = new Set();
    const rows = [];
    for (let i = hdr.index + 1; i < aoa.length; i++) {
      const r = aoa[i] || [];
      const placa = normPlaca(r[iPlaca]);
      if (!placa || seen.has(placa)) continue; // primeira ocorrência vale (igual ao Excel)
      seen.add(placa);
      rows.push([
        placa,
        (r[iTransp] ?? "").toString().trim(),
        iMot >= 0 ? (r[iMot] ?? "").toString().trim() : "",
        iTipo >= 0 ? (r[iTipo] ?? "").toString().trim() : "",
      ]);
    }
    if (!rows.length) throw new Error(`"${file.name}": nenhuma placa encontrada.`);
    return { name: file.name, sheet: sheetName, rows };
  }
  throw new Error(`"${file.name}" não parece um relatório de veículos: não achei as colunas Placa e Transportadora.`);
}

/* ------------------------------ banco ------------------------------ */
export async function loadFilesMeta() {
  const meta = await getJSON(KEYS.files);
  return meta && Array.isArray(meta.files) ? meta : { files: [] };
}

async function loadFileData(f) {
  const parts = await Promise.all(
    Array.from({ length: f.parts }, async (_, p) => {
      const r = await storage.get(KEYS.filePart(f.id, p));
      if (!r || !r.value) throw new Error(`Não consegui ler o relatório "${f.name}" do banco (parte ${p + 1}).`);
      return unpackValue(r.value);
    })
  );
  const sits = parts[0]?.sits || [];
  const rows = parts.flatMap((p) => p.rows);
  return { ...f, sits, rows };
}

export async function loadVehicles() {
  const r = await storage.get(KEYS.veiculos);
  if (!r || !r.value) return null;
  return unpackValue(r.value);
}

async function saveFileData(parsed, previous) {
  const parts = Math.max(1, Math.ceil(parsed.rows.length / PART_ROWS));
  for (let p = 0; p < parts; p++) {
    const value = await packValue({ v: 1, sits: parsed.sits, rows: parsed.rows.slice(p * PART_ROWS, (p + 1) * PART_ROWS) });
    await mustSet(KEYS.filePart(parsed.id, p), value);
  }
  if (previous && previous.parts > parts) {
    for (let p = parts; p < previous.parts; p++) await storage.del(KEYS.filePart(parsed.id, p));
  }
  return {
    id: parsed.id,
    name: parsed.name,
    rows: parsed.rows.length,
    parts,
    minRota: parsed.minRota,
    maxRota: parsed.maxRota,
    uploadedAt: new Date().toISOString(),
  };
}

/* --------------------- junção (lógica do Power Query) --------------------- */
// Uma linha por NF. Se alguma linha da NF tem "Data Entrega Realizada", vale ela
// (regra do "Histórico Tratado"). Entre linhas do mesmo tipo, vale a de Data Rota
// mais recente. Empate de Data Rota entre relatórios diferentes: vale o relatório
// enviado por último (é o retrato mais atual da nota). Dentro do mesmo relatório,
// fica a primeira linha.
export function combine(fileDatas) {
  const map = new Map();
  const sorted = [...fileDatas].sort((a, b) =>
    (a.uploadedAt || "\uffff").localeCompare(b.uploadedAt || "\uffff") ||
    a.name.localeCompare(b.name, "pt-BR", { numeric: true }));
  sorted.forEach((f, fi) => {
    for (const r of f.rows) {
      const key = String(r[0]);
      const rec = { r, sit: f.sits[r[4]] ?? "Não informado", file: f.name, fi };
      const prev = map.get(key);
      if (!prev) { map.set(key, rec); continue; }
      const pd = prev.r[3] !== null, nd = r[3] !== null;
      if (pd && !nd) continue;
      if (!pd && nd) { map.set(key, rec); continue; }
      const pr = prev.r[2] ?? -Infinity, nr = r[2] ?? -Infinity;
      if (nr > pr || (nr === pr && fi !== prev.fi)) map.set(key, rec);
    }
  });
  return map;
}

// Relatórios já na base que parecem outra versão do mesmo período de um relatório
// novo (nome diferente, mas a maioria das notas em comum).
function findOtherVersions(parsed, datas) {
  const parsedIds = new Set(parsed.map((p) => p.id));
  const found = new Map();
  for (const p of parsed) {
    const nfs = new Set(p.rows.map((r) => String(r[0])));
    for (const d of datas) {
      if (parsedIds.has(d.id) || found.has(d.id)) continue;
      let common = 0;
      for (const r of d.rows) if (nfs.has(String(r[0]))) common++;
      const base = Math.min(nfs.size, d.rows.length) || 1;
      if (common / base >= 0.5) found.set(d.id, { id: d.id, name: d.name, parts: d.parts, novo: p.name });
    }
  }
  return [...found.values()];
}

function vehicleMaps(veh) {
  const transp = {}, motorista = {}, tipo = {};
  for (const [placa, t, m, tp] of veh?.rows || []) {
    transp[placa] = t;
    if (m) motorista[placa] = m;
    if (tp) tipo[placa] = tp;
  }
  return { transp, motorista, tipo };
}

// Gera as mesmas colunas calculadas da aba "Status Atual".
export function deriveRows(map, veh, nowMin = nowNaiveMin()) {
  const vm = vehicleMaps(veh);
  const out = [];
  for (const { r, sit, file } of map.values()) {
    const [nf, rota, rotaMin, entMin, , placa, cliente, valor, peso] = r;
    const [pedido = null, entregador = null, devMin = null, motivo = null] = r.slice(9);
    const diasAte = entMin !== null && rotaMin !== null ? Math.trunc((entMin - rotaMin) / 1440) : null;
    const diasAberto = entMin !== null ? 0 : rotaMin !== null ? Math.trunc((nowMin - rotaMin) / 1440) : 0;
    const base = diasAte === null ? diasAberto : diasAte;
    const sla = base <= 1 ? "No Prazo" : base <= 3 ? "Atenção" : "Fora do Prazo";
    const prazo = diasAte === null ? "Pendente" : diasAte < 0 ? "Antes de 24 horas" : diasAte <= 1 ? "24 horas" : diasAte === 2 ? "48 horas" : "Acima de 48 horas";
    const pk = normPlaca(placa);
    out.push({
      "Nota Fiscal": nf,
      "Rota": rota,
      "Data Rota": naiveToLocalDate(rotaMin),
      "Placa": placa,
      "Transportadora": vm.transp[pk] || null,
      "Motorista": vm.motorista[pk] || null,
      "Nome do Cliente": cliente,
      "Peso": peso,
      "Valor Venda": valor,
      "Situação da entrega": sit,
      "Data Entrega Realizada": naiveToLocalDate(entMin),
      "Dias até a entrega": diasAte,
      "Dias em Aberto": diasAberto,
      "Mês da Rota": monthLabel(rotaMin),
      "SLA": sla,
      "Prazo de Entrega": prazo,
      "Nome da Origem": file,
      "Pedido": pedido,
      "Nome do Entregador": entregador,
      "Data Devolução": naiveToLocalDate(devMin),
      "Descrição Motivo": motivo,
    });
  }
  return out;
}

function unmatchedPlates(rows) {
  const c = {};
  for (const r of rows) {
    if (r["Transportadora"]) continue;
    const p = (r["Placa"] || "").toString().trim() || "Sem placa";
    c[p] = (c[p] || 0) + 1;
  }
  return Object.entries(c).map(([placa, notas]) => ({ placa, notas })).sort((a, b) => b.notas - a.notas);
}

function diffMaps(oldMap, newMap) {
  let novas = 0, alteradas = 0;
  for (const [k, n] of newMap) {
    const o = oldMap.get(k);
    if (!o) { novas++; continue; }
    if (o.sit !== n.sit || o.r[3] !== n.r[3] || o.r[5] !== n.r[5]) alteradas++;
  }
  return { novas, alteradas };
}

/* ------------------------ recálculo do resumo ------------------------ */
async function buildAndSaveSummary({ map, veh, meta, buildSummary, onStatus }) {
  onStatus?.("Calculando indicadores...");
  const rows = deriveRows(map, veh);
  const motoristaMap = vehicleMaps(veh).motorista;
  const summary = buildSummary(rows, Object.keys(motoristaMap).length ? motoristaMap : null);
  const semTransp = unmatchedPlates(rows);
  summary.base = {
    files: meta.files.map((f) => ({ name: f.name, rows: f.rows, uploadedAt: f.uploadedAt, minRota: f.minRota, maxRota: f.maxRota })),
    veiculos: veh ? { name: veh.name, count: veh.rows.length, uploadedAt: veh.uploadedAt } : null,
    semTransportadora: semTransp.slice(0, 30),
    semTransportadoraTotal: semTransp.reduce((s, x) => s + x.notas, 0),
  };
  onStatus?.("Salvando painel (alimenta também o portal do parceiro)...");
  await mustSet(KEYS.summary, JSON.stringify(summary));
  const verify = await getJSON(KEYS.summary);
  if (!verify || verify.generatedAt !== summary.generatedAt) {
    throw new Error("A gravação do painel não pôde ser confirmada. Clique em \"Recalcular painel\".");
  }
  return verify;
}

async function loadEverything(onStatus) {
  onStatus?.("Lendo base salva...");
  const [meta, veh] = await Promise.all([loadFilesMeta(), loadVehicles()]);
  let done = 0;
  const datas = await Promise.all(
    meta.files.map(async (f) => {
      const d = await loadFileData(f);
      done++;
      onStatus?.(`Lendo base salva... ${done}/${meta.files.length} relatórios`);
      return d;
    })
  );
  return { meta, veh, datas };
}

/** Adiciona/substitui relatórios mensais e recalcula o painel. */
export async function addReports(files, { buildSummary, onStatus, confirm, currentTotal }) {
  const parsed = [];
  for (const file of files) {
    onStatus?.(`Lendo ${file.name}...`);
    parsed.push(await parseReportFile(file));
  }
  const { meta, veh, datas } = await loadEverything(onStatus);
  const oldMap = combine(datas);

  // Outras versões do mesmo período com outro nome (ex.: HistoricoNf (3).xlsx e Baixas 12.26.xlsx)
  const others = findOtherVersions(parsed, datas);
  let removed = [];
  if (others.length && confirm) {
    const list = others.map((o) => `• ${o.name}`).join("\n");
    const ok = await confirm(
      `Estes relatórios já na base parecem ser versões antigas do mesmo período de ${[...new Set(others.map((o) => o.novo))].join(", ")}:\n\n${list}\n\n` +
      `Substituir ${others.length > 1 ? "essas versões" : "essa versão"} ${parsed.length > 1 ? "pelos arquivos novos" : "pelo arquivo novo"}? (Recomendado — versões antigas podem manter notas como pendentes depois da baixa.)`
    );
    if (ok) removed = others;
  }
  const removedIds = new Set(removed.map((o) => o.id));

  const stamp = Date.now();
  parsed.forEach((p, i) => { p.uploadedAt = new Date(stamp + i).toISOString(); });
  const byId = new Map(datas.filter((d) => !removedIds.has(d.id)).map((d) => [d.id, d]));
  for (const p of parsed) byId.set(p.id, { ...p });
  const newMap = combine([...byId.values()]);

  if (!meta.files.length && currentTotal && newMap.size < currentTotal * 0.6 && confirm) {
    const ok = await confirm(
      `É a primeira carga da base e ela terá ${newMap.size.toLocaleString("pt-BR")} notas, mas o painel atual mostra ${currentTotal.toLocaleString("pt-BR")}. ` +
      `Parece que faltam relatórios — o ideal é enviar todos os arquivos mensais da pasta de uma vez. Continuar mesmo assim?`
    );
    if (!ok) return { cancelled: true };
  }

  const prevById = new Map(meta.files.map((f) => [f.id, f]));
  const newFilesMeta = new Map(meta.files.filter((f) => !removedIds.has(f.id)).map((f) => [f.id, f]));
  for (const p of parsed) {
    onStatus?.(`Salvando ${p.name} (${p.rows.length.toLocaleString("pt-BR")} notas)...`);
    newFilesMeta.set(p.id, { ...(await saveFileData(p, prevById.get(p.id))), uploadedAt: p.uploadedAt });
  }
  const newMeta = {
    files: [...newFilesMeta.values()].sort((a, b) => a.name.localeCompare(b.name, "pt-BR", { numeric: true })),
    updatedAt: new Date().toISOString(),
  };
  await mustSet(KEYS.files, JSON.stringify(newMeta));
  for (const o of removed) {
    onStatus?.(`Removendo versão antiga ${o.name}...`);
    for (let pt = 0; pt < o.parts; pt++) await storage.del(KEYS.filePart(o.id, pt));
  }

  const summary = await buildAndSaveSummary({ map: newMap, veh, meta: newMeta, buildSummary, onStatus });
  const diff = diffMaps(oldMap, newMap);
  return {
    summary,
    stats: {
      arquivos: parsed.map((p) => ({ name: p.name, rows: p.rows.length, substituiu: prevById.has(p.id) })),
      removidos: removed.map((o) => o.name),
      ...diff,
      totalNotas: newMap.size,
    },
  };
}

/** Atualiza o relatório de veículos e recalcula transportadora/motorista de todas as notas. */
export async function updateVehicles(file, { buildSummary, onStatus }) {
  onStatus?.(`Lendo ${file.name}...`);
  const parsed = await parseVehiclesFile(file);
  const veh = { v: 1, name: file.name, uploadedAt: new Date().toISOString(), rows: parsed.rows };
  const { meta, datas } = await loadEverything(onStatus);
  onStatus?.("Salvando veículos...");
  await mustSet(KEYS.veiculos, await packValue(veh));
  if (!meta.files.length) return { summary: null, stats: { veiculos: parsed.rows.length } };
  const summary = await buildAndSaveSummary({ map: combine(datas), veh, meta, buildSummary, onStatus });
  return { summary, stats: { veiculos: parsed.rows.length, transportadoras: new Set(parsed.rows.map((r) => r[1])).size } };
}

/** Remove um relatório da base (ex.: enviado por engano) e recalcula. */
export async function removeReport(fileId, { buildSummary, onStatus }) {
  const { meta, veh, datas } = await loadEverything(onStatus);
  const target = meta.files.find((f) => f.id === fileId);
  if (!target) throw new Error("Relatório não encontrado na base.");
  const newMeta = { files: meta.files.filter((f) => f.id !== fileId), updatedAt: new Date().toISOString() };
  await mustSet(KEYS.files, JSON.stringify(newMeta));
  for (let p = 0; p < target.parts; p++) await storage.del(KEYS.filePart(fileId, p));
  const summary = await buildAndSaveSummary({ map: combine(datas.filter((d) => d.id !== fileId)), veh, meta: newMeta, buildSummary, onStatus });
  return { summary };
}

/** Recalcula o painel com o que já está salvo (atualiza "dias em aberto"). */
export async function recalcAll({ buildSummary, onStatus }) {
  const { meta, veh, datas } = await loadEverything(onStatus);
  if (!meta.files.length) throw new Error("A base ainda não tem relatórios.");
  return { summary: await buildAndSaveSummary({ map: combine(datas), veh, meta, buildSummary, onStatus }) };
}

/* ------------------- planilha "Status Atual" (download) ------------------- */
// Versão enxuta da aba Status Atual da antiga Controle_de_Baixas: uma linha por NF.
const STATUS_ATUAL_COLS = [
  { h: "Nota Fiscal", w: 11, get: (r) => r["Nota Fiscal"] },
  { h: "Pedido", w: 10, get: (r) => r["Pedido"] },
  { h: "Data Rota", w: 11, style: "date", date: true, get: (r) => r["Data Rota"] },
  { h: "Mês da Rota", w: 10, get: (r) => r["Mês da Rota"] },
  { h: "Rota", w: 9, get: (r) => r["Rota"] },
  { h: "Placa", w: 9, get: (r) => r["Placa"] },
  { h: "Transportadora", w: 30, get: (r) => r["Transportadora"] || "Não informado" },
  { h: "Motorista", w: 28, get: (r) => r["Motorista"] || r["Nome do Entregador"] },
  { h: "Nome do Cliente", w: 40, get: (r) => r["Nome do Cliente"] },
  { h: "Peso (kg)", w: 10, style: "decimal", get: (r) => r["Peso"] },
  { h: "Valor Venda", w: 12, style: "money", get: (r) => r["Valor Venda"] },
  { h: "Situação da entrega", w: 20, get: (r) => r["Situação da entrega"] },
  { h: "Data Entrega Realizada", w: 17, style: "datetime", date: true, get: (r) => r["Data Entrega Realizada"] },
  { h: "Data Devolução", w: 16, style: "datetime", date: true, get: (r) => r["Data Devolução"] },
  { h: "Motivo da Devolução", w: 30, get: (r) => r["Descrição Motivo"] },
  { h: "Dias até a entrega", w: 9, get: (r) => r["Dias até a entrega"] },
  { h: "Dias em Aberto", w: 9, get: (r) => r["Dias em Aberto"] },
  { h: "SLA", w: 13, get: (r) => r["SLA"] },
  { h: "Prazo de Entrega", w: 17, get: (r) => r["Prazo de Entrega"] },
  { h: "Relatório de origem", w: 18, get: (r) => r["Nome da Origem"] },
];

// Data local → número de série do Excel (sem conversão de fuso).
function excelSerial(d) {
  return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes()) / 86400000 + 25569;
}

/** Baixa a planilha "Status Atual" (uma linha por NF), montada a partir da base do site. */
export async function exportStatusAtual({ onStatus } = {}) {
  const { meta, veh, datas } = await loadEverything(onStatus);
  if (!meta.files.length) throw new Error("A base ainda não tem relatórios.");
  onStatus?.("Montando planilha...");
  const rows = deriveRows(combine(datas), veh);
  // mais recentes primeiro, como o painel
  rows.sort((a, b) => (b["Data Rota"]?.getTime() ?? 0) - (a["Data Rota"]?.getTime() ?? 0) || String(b["Nota Fiscal"]).localeCompare(String(a["Nota Fiscal"]), "pt-BR", { numeric: true }));

  const d = new Date();
  const stamp = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  const fileName = `Status_Atual_Baixas_${stamp}.xlsx`;
  onStatus?.("Gerando arquivo...");
  await new Promise((r) => setTimeout(r, 30)); // deixa a tela mostrar o aviso antes do trabalho pesado
  const data = rows.map((r) => STATUS_ATUAL_COLS.map((c) => {
    const v = c.get(r);
    if (c.date) return v instanceof Date ? excelSerial(v) : null;
    return v;
  }));
  const zipped = buildXlsx({
    sheetName: "Status Atual",
    columns: STATUS_ATUAL_COLS.map((c) => ({ header: c.h, width: c.w, style: c.style })),
    rows: data,
  });
  const blob = new Blob([zipped], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = fileName;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
  return { fileName, rows: rows.length };
}
