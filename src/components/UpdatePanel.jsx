import React, { useEffect, useRef, useState, useCallback } from "react";
import {
  X, FileSpreadsheet, Truck, UploadCloud, Trash2, Loader2, CheckCircle2, AlertTriangle,
  RefreshCw, Download, Info, Database,
} from "lucide-react";
import {
  addReports, updateVehicles, removeReport, recalcAll, exportStatusAtual, loadFilesMeta, loadVehicles,
} from "../lib/baseStore";

const C = {
  bg: "#F4F2EC", panel: "#ffffff", panelAlt: "#FAF8F4", border: "#E3DED6", borderLight: "#D4CFC9",
  text: "#1C1A18", textDim: "#5E5853", textFaint: "#7A726B",
  orange: "#EC6F01", orangeDim: "#F7C8A0", orangeSoft: "#FFF1E3", navy: "#003563", black: "#010101",
  green: "#1F7A4D", greenSoft: "#E8F3EC", teal: "#2F6F73", amber: "#C77A0A", amberSoft: "#FFF6E6", red: "#C62828", redSoft: "#FDECEC",
};
const FONT_TITLE = "Sora, Roboto, 'Segoe UI', sans-serif";

const fmtInt = (n) => (n ?? 0).toLocaleString("pt-BR");
const fmtDateTime = (iso) => (iso ? new Date(iso).toLocaleString("pt-BR", { dateStyle: "short", timeStyle: "short" }) : "—");
function fmtNaiveDay(min) {
  if (min === null || min === undefined) return "—";
  const d = new Date(min * 60000);
  return `${String(d.getUTCDate()).padStart(2, "0")}/${String(d.getUTCMonth() + 1).padStart(2, "0")}`;
}

function DropZone({ multiple, disabled, onFiles, title, hint }) {
  const inputRef = useRef(null);
  const [over, setOver] = useState(false);
  return (
    <div
      onClick={() => !disabled && inputRef.current?.click()}
      onDragOver={(e) => { e.preventDefault(); if (!disabled) setOver(true); }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault(); setOver(false);
        if (disabled) return;
        const files = [...(e.dataTransfer.files || [])].filter((f) => /\.(xlsx|xlsm|xls|csv)$/i.test(f.name));
        if (files.length) onFiles(multiple ? files : [files[0]]);
      }}
      style={{
        border: `1.5px dashed ${over ? C.orange : C.borderLight}`, background: over ? C.orangeSoft : C.panelAlt,
        borderRadius: 10, padding: "18px 14px", display: "flex", flexDirection: "column", alignItems: "center", gap: 6,
        cursor: disabled ? "default" : "pointer", opacity: disabled ? 0.6 : 1, textAlign: "center", transition: "all .15s",
      }}
    >
      <UploadCloud size={22} color={C.orange} />
      <div style={{ fontSize: 13, fontWeight: 700, color: C.text }}>{title}</div>
      <div style={{ fontSize: 11.5, color: C.textFaint, maxWidth: 320 }}>{hint}</div>
      <input
        ref={inputRef} type="file" accept=".xlsx,.xlsm,.xls,.csv" multiple={multiple} style={{ display: "none" }}
        onChange={(e) => { const fs = [...(e.target.files || [])]; e.target.value = ""; if (fs.length) onFiles(fs); }}
      />
    </div>
  );
}

function Card({ step, icon: Icon, title, subtitle, children }) {
  return (
    <div style={{ background: C.panel, border: `1px solid ${C.border}`, borderRadius: 16, padding: 20, display: "flex", flexDirection: "column", gap: 14, flex: "1 1 400px", minWidth: 0 }}>
      <div style={{ display: "flex", gap: 10, alignItems: "flex-start" }}>
        <div style={{ width: 32, height: 32, borderRadius: 8, background: C.orangeSoft, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
          <Icon size={17} color={C.orange} />
        </div>
        <div>
          <div style={{ fontSize: 15, fontWeight: 700, color: C.text, fontFamily: FONT_TITLE }}><span style={{ color: C.orange }}>{step}</span> · {title}</div>
          <div style={{ fontSize: 11.5, color: C.textFaint, marginTop: 2 }}>{subtitle}</div>
        </div>
      </div>
      {children}
    </div>
  );
}

const th = { textAlign: "left", fontSize: 10.5, textTransform: "uppercase", letterSpacing: "0.04em", color: C.textFaint, fontWeight: 700, padding: "6px 8px", borderBottom: `1px solid ${C.border}` };
const td = { fontSize: 12, color: C.text, padding: "7px 8px", borderBottom: `1px solid ${C.border}`, whiteSpace: "nowrap" };

export default function UpdatePanel({ open, onClose, summary, onUpdated, buildSummary }) {
  const [filesMeta, setFilesMeta] = useState(null);
  const [vehInfo, setVehInfo] = useState(null);
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState("");
  const [error, setError] = useState(null);
  const [result, setResult] = useState(null);

  const refreshMeta = useCallback(async () => {
    const meta = await loadFilesMeta();
    setFilesMeta(meta.files);
    if (summary?.base?.veiculos) setVehInfo(summary.base.veiculos);
    else {
      const v = await loadVehicles().catch(() => null);
      setVehInfo(v ? { name: v.name, count: v.rows.length, uploadedAt: v.uploadedAt } : null);
    }
  }, [summary]);

  useEffect(() => { if (open) { setError(null); refreshMeta(); } }, [open, refreshMeta]);

  if (!open) return null;

  const run = async (fn, success) => {
    setBusy(true); setError(null); setResult(null);
    try {
      const out = await fn();
      if (out?.cancelled) { setStatus(""); return; }
      if (out?.summary) onUpdated(out.summary);
      setResult(success(out));
      await refreshMeta();
      if (out?.summary?.base?.veiculos) setVehInfo(out.summary.base.veiculos);
    } catch (e) {
      console.error(e);
      setError(e.message || "Erro ao atualizar.");
    } finally {
      setBusy(false); setStatus("");
    }
  };

  const ctx = { buildSummary, onStatus: setStatus };

  const onReports = (files) => run(
    () => addReports(files, { ...ctx, currentTotal: summary?.total, confirm: async (msg) => window.confirm(msg) }),
    ({ stats }) => ({
      title: "Painel atualizado",
      lines: [
        ...stats.arquivos.map((a) => `${a.name}: ${fmtInt(a.rows)} notas lidas${a.substituiu ? " (substituiu a versão anterior)" : " (novo na base)"}`),
        ...(stats.removidos?.length ? [`Versões antigas removidas da base: ${stats.removidos.join(", ")}`] : []),
        `${fmtInt(stats.novas)} notas novas · ${fmtInt(stats.alteradas)} com situação ou entrega alterada · ${fmtInt(stats.totalNotas)} notas no total`,
      ],
    })
  );

  const onVehicles = ([file]) => run(
    async () => {
      const out = await updateVehicles(file, ctx);
      setVehInfo({ name: file.name, count: out.stats.veiculos, uploadedAt: new Date().toISOString() });
      return out;
    },
    ({ stats }) => ({
      title: "Veículos atualizados",
      lines: [`${fmtInt(stats.veiculos)} placas${stats.transportadoras ? ` de ${stats.transportadoras} transportadoras` : ""} · transportadora e motorista recalculados em todas as notas`],
    })
  );

  const onRemove = (f) => {
    if (!window.confirm(`Remover "${f.name}" da base? As notas desse relatório saem do painel (dá para enviar o arquivo de novo depois).`)) return;
    run(() => removeReport(f.id, ctx), () => ({ title: "Relatório removido", lines: [`${f.name} saiu da base e o painel foi recalculado.`] }));
  };

  const onRecalc = () => run(() => recalcAll(ctx), () => ({ title: "Painel recalculado", lines: ["Dias em aberto e SLA das pendências atualizados para hoje."] }));
  const onExport = () => run(() => exportStatusAtual(ctx), (out) => ({ title: "Planilha baixada", lines: [`${out.fileName} · ${fmtInt(out.rows)} notas · salva nos seus downloads.`] }));

  const empty = filesMeta && filesMeta.length === 0;
  const semTransp = summary?.base?.semTransportadora || [];
  const semTranspTotal = summary?.base?.semTransportadoraTotal || 0;

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(16,24,40,0.45)", zIndex: 50, display: "flex", alignItems: "flex-start", justifyContent: "center", padding: "32px 16px", overflowY: "auto" }}
      onClick={(e) => { if (e.target === e.currentTarget && !busy) onClose(); }}>
      <div style={{ background: C.bg, borderRadius: 18, width: "100%", maxWidth: 1040, boxShadow: "0 20px 50px rgba(16,24,40,0.25)", overflow: "hidden" }}>
        <div style={{ background: `linear-gradient(110deg, #B5480D 0%, #51240D 62%, ${C.black} 100%)`, padding: "18px 22px", display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 12 }}>
          <div>
            <div style={{ fontSize: 19, fontWeight: 700, color: "#fff", fontFamily: FONT_TITLE, letterSpacing: "-0.01em" }}>Atualizar dados do painel</div>
            <div style={{ fontSize: 12.5, color: "#EBEBE3", marginTop: 4 }}>
              Envie aqui os relatórios que antes iam para a pasta da rede. O painel e o portal dos parceiros são recalculados na hora — sem planilha.
            </div>
          </div>
          <button onClick={onClose} disabled={busy} title="Fechar" aria-label="Fechar" style={{ background: "transparent", border: "none", cursor: busy ? "default" : "pointer", color: "#EBEBE3", padding: 4 }}>
            <X size={20} />
          </button>
        </div>

        <div style={{ padding: 20, display: "flex", flexDirection: "column", gap: 14 }}>
          {empty && (
            <div style={{ display: "flex", gap: 10, background: C.amberSoft, border: `1px solid ${C.amber}`, color: "#92400e", borderRadius: 10, padding: "10px 14px", fontSize: 12.5 }}>
              <Info size={16} style={{ flexShrink: 0, marginTop: 1 }} />
              <div><strong>Primeira carga:</strong> selecione de uma vez todos os relatórios mensais da pasta <em>Relatórios de Baixas</em> (Baixas 01.26 até o mês atual) e depois o relatório de veículos. Nas próximas vezes, basta enviar o relatório do mês que mudou.</div>
            </div>
          )}

          {(busy || status) && (
            <div style={{ display: "flex", alignItems: "center", gap: 8, background: "#e6f4ff", border: "1px solid #93c5fd", color: "#1d4ed8", borderRadius: 10, padding: "10px 14px", fontSize: 12.5 }}>
              <Loader2 size={15} className="spin" /> {status || "Processando..."}
            </div>
          )}
          {error && (
            <div style={{ display: "flex", alignItems: "flex-start", gap: 8, background: C.redSoft, border: `1px solid ${C.red}`, color: C.red, borderRadius: 10, padding: "10px 14px", fontSize: 12.5 }}>
              <AlertTriangle size={15} style={{ flexShrink: 0, marginTop: 1 }} /> {error}
            </div>
          )}
          {result && !busy && (
            <div style={{ display: "flex", alignItems: "flex-start", gap: 8, background: C.greenSoft, border: `1px solid ${C.green}`, color: "#166534", borderRadius: 10, padding: "10px 14px", fontSize: 12.5 }}>
              <CheckCircle2 size={15} style={{ flexShrink: 0, marginTop: 1 }} />
              <div><strong>{result.title}</strong>{result.lines.map((l, i) => <div key={i}>{l}</div>)}</div>
            </div>
          )}

          <div style={{ display: "flex", gap: 14, flexWrap: "wrap", alignItems: "stretch" }}>
            <Card step="1" icon={FileSpreadsheet} title="Relatórios de baixas" subtitle="Arquivos Baixas MM.AA.xlsx (aba HBMDM). Mesmo nome = substitui a versão anterior.">
              <DropZone multiple disabled={busy} onFiles={onReports}
                title="Arraste os relatórios aqui ou clique para escolher"
                hint="Pode selecionar vários de uma vez. Ex.: envie o Baixas 11.26.xlsx atualizado." />
              <div>
                <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12, fontWeight: 700, color: C.textDim, marginBottom: 6 }}>
                  <Database size={13} /> Relatórios na base {filesMeta ? `(${filesMeta.length})` : ""}
                </div>
                <div style={{ border: `1px solid ${C.border}`, borderRadius: 8, overflow: "auto", maxHeight: 290, background: C.panel }}>
                  <table style={{ width: "100%", borderCollapse: "collapse" }}>
                    <thead style={{ position: "sticky", top: 0, background: C.panel }}>
                      <tr><th style={th}>Arquivo</th><th style={th}>Rotas</th><th style={{ ...th, textAlign: "right" }}>Notas</th><th style={th}>Enviado em</th><th style={th}></th></tr>
                    </thead>
                    <tbody>
                      {!filesMeta && (<tr><td style={{ ...td, color: C.textFaint }} colSpan={5}>Carregando...</td></tr>)}
                      {empty && (<tr><td style={{ ...td, color: C.textFaint }} colSpan={5}>Nenhum relatório enviado ainda.</td></tr>)}
                      {(filesMeta || []).slice().reverse().map((f) => (
                        <tr key={f.id}>
                          <td style={{ ...td, fontWeight: 600 }}>{f.name}</td>
                          <td style={{ ...td, color: C.textDim }}>{fmtNaiveDay(f.minRota)} – {fmtNaiveDay(f.maxRota)}</td>
                          <td style={{ ...td, textAlign: "right", fontVariantNumeric: "tabular-nums" }}>{fmtInt(f.rows)}</td>
                          <td style={{ ...td, color: C.textDim }}>{fmtDateTime(f.uploadedAt)}</td>
                          <td style={{ ...td, textAlign: "right" }}>
                            <button onClick={() => onRemove(f)} disabled={busy} title="Remover da base" style={{ background: "transparent", border: "none", cursor: busy ? "default" : "pointer", color: C.textFaint, padding: 2 }}>
                              <Trash2 size={14} />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </Card>

            <Card step="2" icon={Truck} title="Relatório de veículos" subtitle="Define a transportadora e o motorista de cada placa. Precisa ter as colunas Placa e Transportadora.">
              <div style={{ display: "flex", alignItems: "center", gap: 10, background: vehInfo ? C.panelAlt : C.amberSoft, border: `1px solid ${vehInfo ? C.border : C.amber}`, borderRadius: 8, padding: "10px 12px" }}>
                <Truck size={16} color={vehInfo ? C.navy : C.amber} />
                {vehInfo ? (
                  <div style={{ fontSize: 12 }}>
                    <div style={{ fontWeight: 700, color: C.text }}>{fmtInt(vehInfo.count)} placas cadastradas</div>
                    <div style={{ color: C.textFaint }}>{vehInfo.name} · enviado em {fmtDateTime(vehInfo.uploadedAt)}</div>
                  </div>
                ) : (
                  <div style={{ fontSize: 12, color: "#92400e" }}>Nenhum relatório de veículos enviado — as notas ficam sem transportadora.</div>
                )}
              </div>
              <DropZone disabled={busy} onFiles={onVehicles}
                title={vehInfo ? "Enviar relatório de veículos atualizado" : "Enviar relatório de veículos"}
                hint="Substitui o cadastro atual e recalcula todas as notas." />
              <div>
                <div style={{ fontSize: 12, fontWeight: 700, color: C.textDim, marginBottom: 6 }}>Placas sem transportadora cadastrada</div>
                {!summary?.base ? (
                  <div style={{ fontSize: 12, color: C.textFaint }}>Aparece aqui depois da primeira carga dos relatórios.</div>
                ) : semTransp.length === 0 ? (
                  <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12, color: C.green }}><CheckCircle2 size={13} /> Todas as placas das notas estão no cadastro.</div>
                ) : (
                  <>
                    <div style={{ fontSize: 11.5, color: C.textFaint, marginBottom: 6 }}>{fmtInt(semTranspTotal)} notas aparecem como "Não informado". Inclua estas placas no relatório de veículos:</div>
                    <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                      {semTransp.slice(0, 12).map((p) => (
                        <span key={p.placa} style={{ fontSize: 11.5, background: C.orangeSoft, color: "#7A3200", border: `1px solid ${C.orangeDim}`, borderRadius: 999, padding: "3px 10px", fontVariantNumeric: "tabular-nums", fontWeight: 600 }}>
                          {p.placa} <span style={{ color: C.textFaint }}>· {fmtInt(p.notas)}</span>
                        </span>
                      ))}
                    </div>
                  </>
                )}
              </div>
            </Card>
          </div>

          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, flexWrap: "wrap", paddingTop: 2 }}>
            <div style={{ fontSize: 11.5, color: C.textFaint }}>
              Uma linha por NF: se houver linha com entrega realizada, vale ela; senão, vale a rota mais recente e, no empate, o relatório enviado por último.
            </div>
            <div style={{ display: "flex", gap: 8 }}>
              <button onClick={onRecalc} disabled={busy || empty} title="Recalcula dias em aberto e SLA para a data de hoje, sem enviar arquivo" style={btn(busy || empty)}>
                <RefreshCw size={14} /> Recalcular painel
              </button>
              <button onClick={onExport} disabled={busy || empty} title="Baixa a planilha Status Atual (uma linha por NF)" style={btn(busy || empty)}>
                <Download size={14} /> Baixar planilha Status Atual
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

function btn(disabled) {
  return {
    display: "flex", alignItems: "center", gap: 6, background: C.panel, border: `1px solid ${C.borderLight}`,
    color: C.textDim, borderRadius: 999, padding: "10px 16px", fontSize: 12.5, fontWeight: 600,
    cursor: disabled ? "default" : "pointer", opacity: disabled ? 0.55 : 1,
  };
}
