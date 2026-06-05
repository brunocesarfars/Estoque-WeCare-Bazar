import { useState, useEffect, useMemo } from "react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer, PieChart, Pie, Cell
} from "recharts";
import * as XLSX from "xlsx";

// ─── Constants ────────────────────────────────────────────────────────────────
const FOODS_DEFAULT = [
  "Açúcar Cristal","Achocolatado","Amido de Milho","Arroz",
  "Atum em Lata","Aveia","Biscoito Cream Cracker","Bolacha Recheada",
  "Café Moído","Caldo em Tablete","Creme de Arroz","Creme de Leite",
  "Ervilha em Lata","Extrato de Tomate","Farinha de Mandioca",
  "Farinha de Trigo","Farinha Láctea","Feijão Carioca","Feijão Preto",
  "Fermento em Pó","Fubá","Gelatina","Goiabada","Leite Condensado",
  "Leite em Pó","Macarrão Espaguete","Macarrão Instantâneo",
  "Macarrão Parafuso","Maizena","Milho em Lata","Mingau",
  "Mistura para Bolo","Molho de Tomate","Nescau","Óleo de Soja",
  "Sal","Sardinha em Lata","Tempero Completo","Vinagre"
];

const NAVY  = "#1a3a5c";
const GOLD  = "#c9981a";
const GREEN = "#16a34a";
const RED   = "#dc2626";
const AMBER = "#d97706";
const BLUE  = "#2563eb";
const BG    = "#eef2f7";
const WHITE = "#ffffff";
const GRAY  = "#6b7280";
const LGRAY = "#9ca3af";

const PIE_COLORS = [NAVY, GOLD, GREEN, RED, BLUE, "#7c3aed","#0891b2","#ea580c","#0d9488","#be185d"];

// ─── localStorage hook ──────────────────────────────────────────────────────────
function useStored(key, initial) {
  const [val, setVal] = useState(() => {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : initial;
    } catch { return initial; }
  });
  useEffect(() => {
    try { localStorage.setItem(key, JSON.stringify(val)); } catch {}
  }, [key, val]);
  return [val, setVal];
}

// ─── Helpers ──────────────────────────────────────────────────────────────────
const fmtDateTime = () => new Date().toLocaleString("pt-BR");
const fmtDate = (s) => s ? s.split("-").reverse().join("/") : "—";
const fmtMoney = (n) =>
  Number(n || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
const fmtNum = (n, u = "") =>
  `${Number(n || 0).toLocaleString("pt-BR", { maximumFractionDigits: 2 })}${u ? " " + u : ""}`;

const expiryStatus = (dateStr) => {
  if (!dateStr) return null;
  const days = (new Date(dateStr) - new Date()) / 86400000;
  if (days < 0) return "vencido";
  if (days <= 30) return "proximo";
  return "ok";
};

const makeFilter = (start, end) => (item) => {
  const d = new Date(item.dataISO);
  if (start && d < new Date(start + "T00:00:00")) return false;
  if (end   && d > new Date(end   + "T23:59:59")) return false;
  return true;
};

const sumOf = (arr, field) => arr.reduce((s, x) => s + Number(x[field] || 0), 0);
const uid = () => Date.now() + Math.random().toString(36).slice(2, 7);

// Normaliza data de vencimento para yyyy-mm-dd (aceita dd/mm/aaaa, serial Excel, ISO)
const normalizeDate = (v) => {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "number") {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return isNaN(d) ? "" : d.toISOString().slice(0, 10);
  }
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) {
    let [, d, mo, y] = m;
    if (y.length === 2) y = "20" + y;
    return `${y}-${mo.padStart(2, "0")}-${d.padStart(2, "0")}`;
  }
  return "";
};

// Converte célula de data/hora em { iso, fmt }; usa "agora" se vazio/inválido
const parseDataHora = (v) => {
  const now = new Date();
  if (v === null || v === undefined || v === "")
    return { iso: now.toISOString(), fmt: now.toLocaleString("pt-BR") };
  if (typeof v === "number") {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    if (!isNaN(d)) return { iso: d.toISOString(), fmt: d.toLocaleString("pt-BR") };
  }
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})[ ,]*(\d{1,2})?:?(\d{1,2})?/);
  if (m) {
    let [, d, mo, y, h = "0", mi = "0"] = m;
    if (y.length === 2) y = "20" + y;
    const dt = new Date(+y, +mo - 1, +d, +h, +mi);
    if (!isNaN(dt)) return { iso: dt.toISOString(), fmt: s };
  }
  const d2 = new Date(s);
  if (!isNaN(d2)) return { iso: d2.toISOString(), fmt: s };
  return { iso: now.toISOString(), fmt: s || now.toLocaleString("pt-BR") };
};

const toNumber = (v) => Number(String(v ?? "").replace(/[^\d.,-]/g, "").replace(",", ".")) || 0;

// ─── Shared UI ────────────────────────────────────────────────────────────────
const inp = {
  width: "100%", padding: "9px 12px", border: "1.5px solid #d1d5db",
  borderRadius: 8, fontSize: 13.5, outline: "none", boxSizing: "border-box",
  fontFamily: "inherit", background: WHITE, color: "#1f2937"
};
const lbl = { fontSize: 11.5, fontWeight: 700, color: NAVY, marginBottom: 4, display: "block", textTransform: "uppercase", letterSpacing: 0.5 };

function Field({ label, children }) {
  return <div style={{ marginBottom: 12 }}><label style={lbl}>{label}</label>{children}</div>;
}

function Btn({ children, onClick, color = NAVY, small, full, outline, disabled }) {
  return (
    <button disabled={disabled} onClick={onClick} style={{
      background: outline ? "transparent" : disabled ? "#9ca3af" : color,
      color: outline ? color : WHITE,
      border: outline ? `2px solid ${color}` : "none",
      borderRadius: 8, padding: small ? "7px 14px" : "10px 22px",
      fontSize: small ? 12.5 : 14, fontWeight: 700, cursor: disabled ? "not-allowed" : "pointer",
      width: full ? "100%" : "auto", fontFamily: "inherit",
      boxShadow: outline ? "none" : "0 2px 6px rgba(0,0,0,0.12)",
      letterSpacing: 0.3
    }}>{children}</button>
  );
}

function StatusBadge({ status }) {
  if (!status) return <span style={{ color: LGRAY, fontSize: 11 }}>—</span>;
  const map = {
    vencido: { label: "Vencido",     bg: "#fee2e2", color: RED   },
    proximo: { label: "Próx. Venc.", bg: "#fef3c7", color: AMBER },
    ok:      { label: "OK",          bg: "#dcfce7", color: GREEN  },
  };
  const { label, bg, color } = map[status];
  return <span style={{ background: bg, color, padding: "3px 9px", borderRadius: 99, fontSize: 11, fontWeight: 700 }}>{label}</span>;
}

function Card({ label, value, color, sub }) {
  return (
    <div style={{ background: WHITE, borderRadius: 12, padding: "14px 18px", boxShadow: "0 2px 8px rgba(0,0,0,0.07)", borderLeft: `4px solid ${color}` }}>
      <div style={{ fontSize: 11, color: GRAY, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 4 }}>{label}</div>
      <div style={{ fontSize: 20, fontWeight: 800, color: NAVY, lineHeight: 1.2 }}>{value}</div>
      {sub && <div style={{ fontSize: 11, color: LGRAY, marginTop: 3 }}>{sub}</div>}
    </div>
  );
}

function Modal({ title, onClose, children, wide }) {
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,23,42,0.55)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 16 }}
      onClick={(e) => e.target === e.currentTarget && onClose()}>
      <div style={{ background: WHITE, borderRadius: 16, padding: "24px 28px", width: "100%", maxWidth: wide ? 720 : 480, maxHeight: "88vh", overflowY: "auto", boxShadow: "0 24px 64px rgba(0,0,0,0.25)" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
          <h2 style={{ margin: 0, color: NAVY, fontSize: 17, fontWeight: 800 }}>{title}</h2>
          <button onClick={onClose} style={{ border: "none", background: "#f1f5f9", borderRadius: 8, width: 34, height: 34, cursor: "pointer", fontSize: 16, color: GRAY, fontWeight: 700 }}>✕</button>
        </div>
        {children}
      </div>
    </div>
  );
}

function Section({ title, children, action, noPad }) {
  return (
    <div style={{ background: WHITE, borderRadius: 12, boxShadow: "0 2px 8px rgba(0,0,0,0.07)", marginBottom: 20, overflow: "hidden" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "13px 20px", background: "#f8fafc", borderBottom: `2px solid ${GOLD}` }}>
        <h3 style={{ margin: 0, color: NAVY, fontSize: 14, fontWeight: 800, textTransform: "uppercase", letterSpacing: 0.5 }}>{title}</h3>
        {action}
      </div>
      <div style={noPad ? {} : { padding: 20 }}>{children}</div>
    </div>
  );
}

function Table({ cols, rows, empty = "Nenhum registro ainda." }) {
  return (
    <div style={{ overflowX: "auto" }}>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
        <thead>
          <tr style={{ background: NAVY }}>
            {cols.map((c, i) => (
              <th key={i} style={{ padding: "10px 13px", textAlign: "left", color: WHITE, fontWeight: 700, whiteSpace: "nowrap", fontSize: 11.5, letterSpacing: 0.3, textTransform: "uppercase" }}>{c}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.length === 0 ? (
            <tr><td colSpan={cols.length} style={{ padding: 28, textAlign: "center", color: LGRAY, fontStyle: "italic" }}>{empty}</td></tr>
          ) : rows.map((row, i) => (
            <tr key={i} style={{ background: i % 2 === 0 ? WHITE : "#f8fafc" }}>
              {row.map((cell, j) => (
                <td key={j} style={{ padding: "9px 13px", borderBottom: "1px solid #f0f0f0", verticalAlign: "middle" }}>{cell}</td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function Divider({ label }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 10, margin: "18px 0 14px", color: GOLD, fontSize: 12, fontWeight: 800, textTransform: "uppercase", letterSpacing: 1 }}>
      <div style={{ flex: 1, height: 1, background: "#e5e7eb" }} />
      {label}
      <div style={{ flex: 1, height: 1, background: "#e5e7eb" }} />
    </div>
  );
}

function DeleteBtn({ onClick }) {
  return (
    <button onClick={onClick} title="Excluir registro" style={{
      background: "#fee2e2", border: "none", borderRadius: 7, width: 30, height: 30,
      cursor: "pointer", color: RED, fontSize: 14, fontWeight: 700, lineHeight: 1
    }}>🗑</button>
  );
}

function ImportBtn({ onChange, color = BLUE }) {
  return (
    <label style={{
      background: color, color: WHITE, borderRadius: 8, padding: "7px 14px",
      fontSize: 12.5, fontWeight: 700, cursor: "pointer", letterSpacing: 0.3,
      boxShadow: "0 2px 6px rgba(0,0,0,0.12)", display: "inline-block"
    }}>
      📤 Importar Excel
      <input type="file" accept=".xlsx,.xls" onChange={onChange} style={{ display: "none" }} />
    </label>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
export default function App() {
  const [tab, setTab] = useState("lancamentos");
  const [customFoods, setCustomFoods] = useStored("ce_customFoods", []);
  const [lancamentos, setLancamentos] = useStored("ce_lancamentos", []);
  const [bazar, setBazar] = useStored("ce_bazar", []);
  const [roupas, setRoupas] = useStored("ce_roupas", []);

  const [periodoInicio, setPeriodoInicio] = useState("");
  const [periodoFim, setPeriodoFim] = useState("");
  const [showRelatorio, setShowRelatorio] = useState(false);
  const [showAddFood, setShowAddFood] = useState(false);
  const [newFood, setNewFood] = useState("");
  const [toast, setToast] = useState(null);
  const [confirmDel, setConfirmDel] = useState(null); // { tipo, id, label }

  // Batch (lote) entry state — shared header + staged items
  const [loteHeader, setLoteHeader] = useState({ responsavel: "", tipo: "entrada" });
  const [loteItem, setLoteItem] = useState({ alimento: "", quantidade: "", unidade: "kg", vencimento: "" });
  const [lote, setLote] = useState([]);

  const [fBazar, setFBazar] = useState({ responsavel: "", tipo: "entrada", descricao: "", valor: "" });
  const [fRoupas, setFRoupas] = useState({ responsavel: "", tipo: "recebida", sacolas: "", kg: "", descricao: "" });

  const allFoods = useMemo(() => [...FOODS_DEFAULT, ...customFoods].sort(), [customFoods]);

  const showToast = (msg, type = "success") => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3200);
  };

  // ── Batch handlers ──
  const addToLote = () => {
    if (!loteItem.alimento || !loteItem.quantidade) {
      showToast("Selecione o alimento e a quantidade.", "error"); return;
    }
    setLote(p => [...p, { ...loteItem, _k: uid() }]);
    setLoteItem({ alimento: "", quantidade: "", unidade: loteItem.unidade, vencimento: "" });
  };

  const removeFromLote = (k) => setLote(p => p.filter(x => x._k !== k));

  const confirmLote = () => {
    if (!loteHeader.responsavel) { showToast("Informe o responsável.", "error"); return; }
    if (lote.length === 0) { showToast("Adicione ao menos um item à lista.", "error"); return; }
    const ts = new Date().toISOString();
    const tsFmt = fmtDateTime();
    const novos = lote.map(it => ({
      id: uid(), dataISO: ts, dataFmt: tsFmt,
      responsavel: loteHeader.responsavel, tipo: loteHeader.tipo,
      alimento: it.alimento, quantidade: it.quantidade, unidade: it.unidade,
      vencimento: it.vencimento, obs: ""
    }));
    setLancamentos(p => [...novos, ...p]);
    setLote([]);
    showToast(`✅ ${novos.length} lançamento(s) registrado(s) com sucesso!`);
  };

  // ── Other handlers ──
  const addBazar = () => {
    if (!fBazar.responsavel || !fBazar.descricao || !fBazar.valor) {
      showToast("Preencha todos os campos obrigatórios.", "error"); return;
    }
    setBazar(p => [{ id: uid(), dataISO: new Date().toISOString(), dataFmt: fmtDateTime(), ...fBazar }, ...p]);
    setFBazar(p => ({ ...p, descricao: "", valor: "" }));
    showToast("✅ Registro do bazar salvo!");
  };

  const addRoupas = () => {
    if (!fRoupas.responsavel || (!fRoupas.sacolas && !fRoupas.kg)) {
      showToast("Preencha responsável e ao menos uma quantidade.", "error"); return;
    }
    setRoupas(p => [{ id: uid(), dataISO: new Date().toISOString(), dataFmt: fmtDateTime(), ...fRoupas }, ...p]);
    setFRoupas(p => ({ ...p, sacolas: "", kg: "", descricao: "" }));
    showToast("✅ Registro de roupas salvo!");
  };

  const addFood = () => {
    const name = newFood.trim();
    if (!name) return;
    if (allFoods.map(f => f.toLowerCase()).includes(name.toLowerCase())) {
      showToast("Alimento já existe na lista.", "error"); return;
    }
    setCustomFoods(p => [...p, name]);
    setNewFood(""); setShowAddFood(false);
    showToast(`✅ "${name}" adicionado com sucesso!`);
  };

  // ── Delete handler ──
  const doDelete = () => {
    if (!confirmDel) return;
    const { tipo, id } = confirmDel;
    if (tipo === "lancamento") setLancamentos(p => p.filter(x => x.id !== id));
    if (tipo === "bazar")      setBazar(p => p.filter(x => x.id !== id));
    if (tipo === "roupas")     setRoupas(p => p.filter(x => x.id !== id));
    setConfirmDel(null);
    showToast("🗑 Registro excluído.");
  };

  // ── Excel export ──
  const exportarExcel = () => {
    const wb = XLSX.utils.book_new();

    const wsLanc = XLSX.utils.aoa_to_sheet([
      ["Data/Hora","Responsável","Tipo","Alimento","Quantidade","Unidade","Vencimento","Observações"],
      ...lancamentos.map(l => [l.dataFmt, l.responsavel, l.tipo === "entrada" ? "Entrada" : "Saída", l.alimento, Number(l.quantidade), l.unidade, fmtDate(l.vencimento), l.obs || ""])
    ]);
    XLSX.utils.book_append_sheet(wb, wsLanc, "Alimentos");

    const wsBazar = XLSX.utils.aoa_to_sheet([
      ["Data/Hora","Responsável","Tipo","Descrição","Valor (R$)"],
      ...bazar.map(b => [b.dataFmt, b.responsavel, b.tipo === "entrada" ? "Entrada" : "Saída", b.descricao, Number(b.valor)])
    ]);
    XLSX.utils.book_append_sheet(wb, wsBazar, "Bazar");

    const wsRoupas = XLSX.utils.aoa_to_sheet([
      ["Data/Hora","Responsável","Tipo","Descrição","Sacolas","Kg"],
      ...roupas.map(r => [r.dataFmt, r.responsavel, r.tipo === "recebida" ? "Recebida" : "Doada", r.descricao || "", Number(r.sacolas || 0), Number(r.kg || 0)])
    ]);
    XLSX.utils.book_append_sheet(wb, wsRoupas, "Roupas");

    const wsEstoque = XLSX.utils.aoa_to_sheet([
      ["Alimento","Entradas","Saídas","Saldo Atual","Unidade","Último Vencimento","Status"],
      ...estoqueMap.map(x => [x.alimento, x.entradas, x.saidas, x.saldo, x.unidade, fmtDate(x.vencimento),
        ({vencido:"Vencido",proximo:"Próximo ao venc.",ok:"OK"}[expiryStatus(x.vencimento)] || "—")])
    ]);
    XLSX.utils.book_append_sheet(wb, wsEstoque, "Estoque Atual");

    const data = new Date().toLocaleDateString("pt-BR").replace(/\//g, "-");
    XLSX.writeFile(wb, `WeCare_relatorio_estoque_${data}.xlsx`);
    showToast("📥 Planilha Excel baixada com sucesso!");
  };

  // ── Excel import ──
  const importarExcel = (e) => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "binary", cellDates: false });
        const getSheet = (keys) => {
          for (const n of wb.SheetNames)
            if (keys.some(k => n.toLowerCase().includes(k))) return wb.Sheets[n];
          return null;
        };
        const newL = [], newB = [], newR = [];

        const shA = getSheet(["aliment"]);
        if (shA) XLSX.utils.sheet_to_json(shA, { header: 1 }).slice(1).forEach(r => {
          if (!r || r.length === 0) return;
          const [dh, resp, tipo, alim, qtd, uni, venc, obs] = r;
          if (!alim || qtd === undefined || qtd === "") return;
          const { iso, fmt } = parseDataHora(dh);
          newL.push({
            id: uid(), dataISO: iso, dataFmt: fmt,
            responsavel: String(resp || "").trim(),
            tipo: /sa[ií]da/i.test(String(tipo)) ? "saida" : "entrada",
            alimento: String(alim).trim(),
            quantidade: toNumber(qtd),
            unidade: String(uni || "kg").trim().toLowerCase() || "kg",
            vencimento: normalizeDate(venc),
            obs: String(obs || "").trim()
          });
        });

        const shB = getSheet(["bazar"]);
        if (shB) XLSX.utils.sheet_to_json(shB, { header: 1 }).slice(1).forEach(r => {
          if (!r || r.length === 0) return;
          const [dh, resp, tipo, desc, valor] = r;
          if ((valor === undefined || valor === "") && !desc) return;
          const { iso, fmt } = parseDataHora(dh);
          newB.push({
            id: uid(), dataISO: iso, dataFmt: fmt,
            responsavel: String(resp || "").trim(),
            tipo: /sa[ií]da|despesa/i.test(String(tipo)) ? "saida" : "entrada",
            descricao: String(desc || "").trim(),
            valor: toNumber(valor)
          });
        });

        const shR = getSheet(["roupa"]);
        if (shR) XLSX.utils.sheet_to_json(shR, { header: 1 }).slice(1).forEach(r => {
          if (!r || r.length === 0) return;
          const [dh, resp, tipo, desc, sac, kg] = r;
          if ((sac === undefined || sac === "") && (kg === undefined || kg === "")) return;
          const { iso, fmt } = parseDataHora(dh);
          newR.push({
            id: uid(), dataISO: iso, dataFmt: fmt,
            responsavel: String(resp || "").trim(),
            tipo: /doad/i.test(String(tipo)) ? "doada" : "recebida",
            descricao: String(desc || "").trim(),
            sacolas: toNumber(sac),
            kg: toNumber(kg)
          });
        });

        if (newL.length + newB.length + newR.length === 0) {
          showToast("Nenhum dado reconhecido. Verifique os nomes das abas e colunas.", "error");
          return;
        }
        if (newL.length) setLancamentos(p => [...newL, ...p]);
        if (newB.length) setBazar(p => [...newB, ...p]);
        if (newR.length) setRoupas(p => [...newR, ...p]);
        showToast(`✅ Importado: ${newL.length} alimento(s), ${newB.length} bazar, ${newR.length} roupa(s).`);
      } catch (err) {
        showToast("Erro ao ler o arquivo. Confira se é um Excel válido.", "error");
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = "";
  };

  // ── Computed ──
  const estoqueMap = useMemo(() => {
    const map = {};
    lancamentos.forEach(l => {
      if (!map[l.alimento]) map[l.alimento] = { alimento: l.alimento, entradas: 0, saidas: 0, vencimento: "", unidade: l.unidade };
      const q = Number(l.quantidade);
      if (l.tipo === "entrada") {
        map[l.alimento].entradas += q;
        if (!map[l.alimento].vencimento || l.vencimento > map[l.alimento].vencimento)
          map[l.alimento].vencimento = l.vencimento;
      } else map[l.alimento].saidas += q;
    });
    return Object.values(map).map(x => ({ ...x, saldo: Math.max(0, x.entradas - x.saidas) }));
  }, [lancamentos]);

  const filterFn = useMemo(() => makeFilter(periodoInicio, periodoFim), [periodoInicio, periodoFim]);
  const lancsFilt = useMemo(() => lancamentos.filter(filterFn), [lancamentos, filterFn]);
  const bazarFilt = useMemo(() => bazar.filter(filterFn), [bazar, filterFn]);
  const roupasFilt = useMemo(() => roupas.filter(filterFn), [roupas, filterFn]);

  const stats = useMemo(() => ({
    alim: {
      entQty: sumOf(lancsFilt.filter(l => l.tipo === "entrada"), "quantidade"),
      saiQty: sumOf(lancsFilt.filter(l => l.tipo === "saida"), "quantidade"),
    },
    bazar: {
      entVal: sumOf(bazarFilt.filter(b => b.tipo === "entrada"), "valor"),
      saiVal: sumOf(bazarFilt.filter(b => b.tipo === "saida"), "valor"),
    },
    roupas: {
      recSac: sumOf(roupasFilt.filter(r => r.tipo === "recebida"), "sacolas"),
      recKg:  sumOf(roupasFilt.filter(r => r.tipo === "recebida"), "kg"),
      doaSac: sumOf(roupasFilt.filter(r => r.tipo === "doada"), "sacolas"),
      doaKg:  sumOf(roupasFilt.filter(r => r.tipo === "doada"), "kg"),
    },
  }), [lancsFilt, bazarFilt, roupasFilt]);

  const barData = useMemo(() => {
    const m = {};
    lancamentos.forEach(l => {
      const k = new Date(l.dataISO).toLocaleString("pt-BR", { month: "short", year: "2-digit" });
      if (!m[k]) m[k] = { mes: k, Entradas: 0, "Saídas": 0 };
      if (l.tipo === "entrada") m[k].Entradas += Number(l.quantidade);
      else m[k]["Saídas"] += Number(l.quantidade);
    });
    return Object.values(m).slice(-8);
  }, [lancamentos]);

  const bazarBarData = useMemo(() => {
    const m = {};
    bazar.forEach(b => {
      const k = new Date(b.dataISO).toLocaleString("pt-BR", { month: "short", year: "2-digit" });
      if (!m[k]) m[k] = { mes: k, Receita: 0, Despesa: 0 };
      if (b.tipo === "entrada") m[k].Receita += Number(b.valor);
      else m[k].Despesa += Number(b.valor);
    });
    return Object.values(m).slice(-8);
  }, [bazar]);

  const pieData = useMemo(() =>
    estoqueMap.filter(x => x.saldo > 0).sort((a, b) => b.saldo - a.saldo).slice(0, 9)
      .map(x => ({ name: x.alimento, value: Number(x.saldo.toFixed(2)) })),
  [estoqueMap]);

  const TABS = [
    { key: "lancamentos", label: "📦 Alimentos" },
    { key: "bazar",       label: "🛍️ Bazar" },
    { key: "roupas",      label: "👗 Roupas" },
    { key: "estoque",     label: "📋 Estoque" },
    { key: "dashboard",   label: "📊 Dashboard" },
    { key: "cadastros",   label: "⚙️ Cadastros" },
  ];

  const askDelete = (tipo, id, label) => setConfirmDel({ tipo, id, label });

  // ═══ TAB: LANÇAMENTOS (com lote) ═══
  const TabLancamentos = () => (
    <>
      <Section title="Lançamento em Lote — Vários Itens de Uma Vez"
        action={<Btn onClick={() => setShowAddFood(true)} color={GOLD} small>+ Novo Alimento</Btn>}>

        {/* Cabeçalho compartilhado */}
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: "0 16px" }}>
          <Field label="Data e Hora (Automática)">
            <input style={{ ...inp, background: "#f1f5f9", color: GRAY }} value={new Date().toLocaleString("pt-BR")} readOnly />
          </Field>
          <Field label="Responsável *">
            <input style={inp} value={loteHeader.responsavel}
              onChange={e => setLoteHeader(p => ({ ...p, responsavel: e.target.value }))}
              placeholder="Nome do responsável..." />
          </Field>
          <Field label="Tipo de Movimentação">
            <select style={inp} value={loteHeader.tipo} onChange={e => setLoteHeader(p => ({ ...p, tipo: e.target.value }))}>
              <option value="entrada">📥 Entrada (Recebimento)</option>
              <option value="saida">📤 Saída (Distribuição)</option>
            </select>
          </Field>
        </div>

        <Divider label="Adicionar itens à lista" />

        {/* Linha de item */}
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr 1.3fr auto", gap: 10, alignItems: "end" }}>
          <div>
            <label style={lbl}>Alimento</label>
            <select style={inp} value={loteItem.alimento} onChange={e => setLoteItem(p => ({ ...p, alimento: e.target.value }))}>
              <option value="">Selecione...</option>
              <optgroup label="— Padrão —">
                {FOODS_DEFAULT.slice().sort().map(f => <option key={f} value={f}>{f}</option>)}
              </optgroup>
              {customFoods.length > 0 && (
                <optgroup label="— Personalizados —">
                  {customFoods.slice().sort().map(f => <option key={f} value={f}>{f}</option>)}
                </optgroup>
              )}
            </select>
          </div>
          <div>
            <label style={lbl}>Qtd.</label>
            <input style={inp} type="number" min="0" step="0.01" value={loteItem.quantidade}
              onChange={e => setLoteItem(p => ({ ...p, quantidade: e.target.value }))} placeholder="0" />
          </div>
          <div>
            <label style={lbl}>Unidade</label>
            <select style={inp} value={loteItem.unidade} onChange={e => setLoteItem(p => ({ ...p, unidade: e.target.value }))}>
              <option value="kg">kg</option>
              <option value="unidade">un.</option>
              <option value="caixa">caixa</option>
              <option value="pacote">pacote</option>
              <option value="lata">lata</option>
              <option value="fardo">fardo</option>
              <option value="saco">saco</option>
            </select>
          </div>
          <div>
            <label style={lbl}>Vencimento</label>
            <input style={inp} type="date" value={loteItem.vencimento}
              onChange={e => setLoteItem(p => ({ ...p, vencimento: e.target.value }))} />
          </div>
          <Btn onClick={addToLote} color={GOLD} small>+ Add</Btn>
        </div>

        {/* Lista staged */}
        {lote.length > 0 && (
          <div style={{ marginTop: 16, border: "1px solid #e5e7eb", borderRadius: 10, overflow: "hidden" }}>
            <Table
              cols={["#", "Alimento", "Qtd.", "Unidade", "Vencimento", "Ação"]}
              rows={lote.map((it, i) => [
                i + 1,
                <strong style={{ color: NAVY }}>{it.alimento}</strong>,
                fmtNum(it.quantidade),
                it.unidade,
                fmtDate(it.vencimento),
                <button onClick={() => removeFromLote(it._k)} style={{ background: "#fee2e2", border: "none", borderRadius: 6, padding: "4px 9px", color: RED, cursor: "pointer", fontWeight: 700, fontSize: 12 }}>Remover</button>
              ])}
            />
          </div>
        )}

        <div style={{ marginTop: 16, display: "flex", gap: 10, alignItems: "center" }}>
          <div style={{ flex: 1 }}>
            <Btn onClick={confirmLote} color={NAVY} full disabled={lote.length === 0}>
              ✅ Lançar Todos ({lote.length} {lote.length === 1 ? "item" : "itens"})
            </Btn>
          </div>
          {lote.length > 0 && <Btn onClick={() => setLote([])} outline color={GRAY}>Limpar Lista</Btn>}
        </div>
        <div style={{ marginTop: 10, fontSize: 12, color: LGRAY }}>
          💡 Adicione quantos itens quiser à lista e registre todos de uma só vez. Todos recebem o mesmo responsável, data/hora e tipo.
        </div>
      </Section>

      <Section title={`Histórico de Lançamentos — ${lancamentos.length} registro(s)`} noPad>
        <Table
          cols={["Data / Hora", "Responsável", "Tipo", "Alimento", "Qtd.", "Unid.", "Vencimento", "Status", ""]}
          rows={lancamentos.map(l => [
            <span style={{ fontSize: 12, color: GRAY }}>{l.dataFmt}</span>,
            l.responsavel,
            l.tipo === "entrada"
              ? <span style={{ color: GREEN, fontWeight: 700 }}>📥 Entrada</span>
              : <span style={{ color: RED, fontWeight: 700 }}>📤 Saída</span>,
            <strong style={{ color: NAVY }}>{l.alimento}</strong>,
            fmtNum(l.quantidade), l.unidade, fmtDate(l.vencimento),
            <StatusBadge status={expiryStatus(l.vencimento)} />,
            <DeleteBtn onClick={() => askDelete("lancamento", l.id, `${l.alimento} (${fmtNum(l.quantidade)} ${l.unidade})`)} />
          ])}
        />
      </Section>
    </>
  );

  // ═══ TAB: BAZAR ═══
  const TabBazar = () => {
    const tEnt = sumOf(bazar.filter(b => b.tipo === "entrada"), "valor");
    const tSai = sumOf(bazar.filter(b => b.tipo === "saida"), "valor");
    return (
      <>
        <Section title="Registro de Entrada / Saída — Bazar">
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "0 16px" }}>
            <Field label="Data e Hora (Automática)">
              <input style={{ ...inp, background: "#f1f5f9", color: GRAY }} value={new Date().toLocaleString("pt-BR")} readOnly />
            </Field>
            <Field label="Responsável *">
              <input style={inp} value={fBazar.responsavel} onChange={e => setFBazar(p => ({ ...p, responsavel: e.target.value }))} placeholder="Nome do responsável..." />
            </Field>
            <Field label="Tipo">
              <select style={inp} value={fBazar.tipo} onChange={e => setFBazar(p => ({ ...p, tipo: e.target.value }))}>
                <option value="entrada">💰 Entrada (Venda / Receita)</option>
                <option value="saida">💸 Saída (Despesa / Custo)</option>
              </select>
            </Field>
            <Field label="Valor (R$) *">
              <input style={inp} type="number" min="0" step="0.01" value={fBazar.valor} onChange={e => setFBazar(p => ({ ...p, valor: e.target.value }))} placeholder="0,00" />
            </Field>
          </div>
          <Field label="Descrição *">
            <input style={inp} value={fBazar.descricao} onChange={e => setFBazar(p => ({ ...p, descricao: e.target.value }))} placeholder="Descreva o item, venda ou despesa..." />
          </Field>
          <Btn onClick={addBazar} color={NAVY} full>💰 Registrar no Bazar</Btn>
        </Section>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 12, marginBottom: 20 }}>
          <Card label="Total de Entradas" value={fmtMoney(tEnt)} color={GREEN} sub="Vendas e receitas" />
          <Card label="Total de Saídas"   value={fmtMoney(tSai)} color={RED}   sub="Despesas e custos" />
          <Card label="Saldo do Bazar"    value={fmtMoney(tEnt - tSai)} color={tEnt - tSai >= 0 ? GOLD : RED} sub="Resultado acumulado" />
        </div>

        <Section title={`Histórico do Bazar — ${bazar.length} registro(s)`} noPad>
          <Table
            cols={["Data / Hora", "Responsável", "Tipo", "Descrição", "Valor", ""]}
            rows={bazar.map(b => [
              <span style={{ fontSize: 12, color: GRAY }}>{b.dataFmt}</span>,
              b.responsavel,
              b.tipo === "entrada"
                ? <span style={{ color: GREEN, fontWeight: 700 }}>💰 Entrada</span>
                : <span style={{ color: RED, fontWeight: 700 }}>💸 Saída</span>,
              b.descricao,
              <strong style={{ color: b.tipo === "entrada" ? GREEN : RED }}>{b.tipo === "saida" ? "- " : ""}{fmtMoney(b.valor)}</strong>,
              <DeleteBtn onClick={() => askDelete("bazar", b.id, b.descricao)} />
            ])}
          />
        </Section>
      </>
    );
  };

  // ═══ TAB: ROUPAS ═══
  const TabRoupas = () => {
    const recSac = sumOf(roupas.filter(r => r.tipo === "recebida"), "sacolas");
    const recKg  = sumOf(roupas.filter(r => r.tipo === "recebida"), "kg");
    const doaSac = sumOf(roupas.filter(r => r.tipo === "doada"), "sacolas");
    const doaKg  = sumOf(roupas.filter(r => r.tipo === "doada"), "kg");
    return (
      <>
        <Section title="Registro de Roupas — Recebidas e Doadas">
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "0 16px" }}>
            <Field label="Data e Hora (Automática)">
              <input style={{ ...inp, background: "#f1f5f9", color: GRAY }} value={new Date().toLocaleString("pt-BR")} readOnly />
            </Field>
            <Field label="Responsável *">
              <input style={inp} value={fRoupas.responsavel} onChange={e => setFRoupas(p => ({ ...p, responsavel: e.target.value }))} placeholder="Nome do responsável..." />
            </Field>
            <Field label="Tipo de Movimento">
              <select style={inp} value={fRoupas.tipo} onChange={e => setFRoupas(p => ({ ...p, tipo: e.target.value }))}>
                <option value="recebida">🎁 Recebida (Doação Recebida)</option>
                <option value="doada">🤝 Doada (Entregue a Beneficiário)</option>
              </select>
            </Field>
            <Field label="Descrição">
              <input style={inp} value={fRoupas.descricao} onChange={e => setFRoupas(p => ({ ...p, descricao: e.target.value }))} placeholder="Ex: Roupas infantis, agasalhos..." />
            </Field>
            <Field label="Quantidade — Sacolas">
              <input style={inp} type="number" min="0" step="1" value={fRoupas.sacolas} onChange={e => setFRoupas(p => ({ ...p, sacolas: e.target.value }))} placeholder="0" />
            </Field>
            <Field label="Quantidade — Kg">
              <input style={inp} type="number" min="0" step="0.1" value={fRoupas.kg} onChange={e => setFRoupas(p => ({ ...p, kg: e.target.value }))} placeholder="0,0" />
            </Field>
          </div>
          <Btn onClick={addRoupas} color={NAVY} full>👗 Registrar Roupas</Btn>
        </Section>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(2, 1fr)", gap: 12, marginBottom: 20 }}>
          <Card label="Recebidas — Sacolas" value={fmtNum(recSac, "sac.")} color={BLUE}  sub="Doações recebidas em sacolas" />
          <Card label="Recebidas — Kg"      value={fmtNum(recKg, "kg")}   color={BLUE}  sub="Doações recebidas em peso" />
          <Card label="Doadas — Sacolas"    value={fmtNum(doaSac, "sac.")} color={GREEN} sub="Doações entregues em sacolas" />
          <Card label="Doadas — Kg"         value={fmtNum(doaKg, "kg")}   color={GREEN} sub="Doações entregues em peso" />
        </div>

        <Section title={`Histórico de Roupas — ${roupas.length} registro(s)`} noPad>
          <Table
            cols={["Data / Hora", "Responsável", "Tipo", "Descrição", "Sacolas", "Kg", ""]}
            rows={roupas.map(r => [
              <span style={{ fontSize: 12, color: GRAY }}>{r.dataFmt}</span>,
              r.responsavel,
              r.tipo === "recebida"
                ? <span style={{ color: BLUE, fontWeight: 700 }}>🎁 Recebida</span>
                : <span style={{ color: GREEN, fontWeight: 700 }}>🤝 Doada</span>,
              r.descricao || <span style={{ color: LGRAY }}>—</span>,
              r.sacolas ? fmtNum(r.sacolas, "sac.") : <span style={{ color: LGRAY }}>—</span>,
              r.kg ? fmtNum(r.kg, "kg") : <span style={{ color: LGRAY }}>—</span>,
              <DeleteBtn onClick={() => askDelete("roupas", r.id, r.descricao || "registro de roupas")} />
            ])}
          />
        </Section>
      </>
    );
  };

  // ═══ TAB: ESTOQUE ═══
  const TabEstoque = () => {
    const ativos = estoqueMap.filter(x => x.saldo > 0).length;
    const alertas = estoqueMap.filter(x => ["proximo","vencido"].includes(expiryStatus(x.vencimento))).length;
    const vencidos = estoqueMap.filter(x => expiryStatus(x.vencimento) === "vencido").length;
    return (
      <>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 12, marginBottom: 20 }}>
          <Card label="Tipos em Estoque" value={ativos} color={NAVY} sub="Alimentos com saldo positivo" />
          <Card label="Alertas de Validade" value={alertas} color={AMBER} sub="Próximos ao vencimento" />
          <Card label="Itens Vencidos" value={vencidos} color={RED} sub="Necessitam descarte" />
        </div>
        <Section title="Posição Atual do Estoque" noPad>
          <Table
            cols={["Alimento", "Entradas", "Saídas", "Saldo Atual", "Unidade", "Últ. Vencimento", "Status"]}
            rows={estoqueMap.slice().sort((a, b) => {
              const o = { vencido: 0, proximo: 1, ok: 2 };
              return (o[expiryStatus(a.vencimento)] ?? 3) - (o[expiryStatus(b.vencimento)] ?? 3);
            }).map(x => [
              <strong style={{ color: NAVY }}>{x.alimento}</strong>,
              <span style={{ color: GREEN }}>{fmtNum(x.entradas)}</span>,
              <span style={{ color: RED }}>{fmtNum(x.saidas)}</span>,
              <strong style={{ color: x.saldo > 0 ? NAVY : RED, fontSize: 14 }}>{fmtNum(x.saldo)}</strong>,
              x.unidade, fmtDate(x.vencimento),
              <StatusBadge status={expiryStatus(x.vencimento)} />
            ])}
            empty="Nenhum lançamento realizado ainda."
          />
        </Section>
      </>
    );
  };

  // ═══ TAB: DASHBOARD ═══
  const TabDashboard = () => (
    <>
      <div style={{ background: WHITE, borderRadius: 12, padding: "16px 20px", boxShadow: "0 2px 8px rgba(0,0,0,0.07)", marginBottom: 20, display: "flex", gap: 12, alignItems: "flex-end", flexWrap: "wrap" }}>
        <div>
          <label style={lbl}>Período — De</label>
          <input style={{ ...inp, width: "auto" }} type="date" value={periodoInicio} onChange={e => setPeriodoInicio(e.target.value)} />
        </div>
        <div>
          <label style={lbl}>Até</label>
          <input style={{ ...inp, width: "auto" }} type="date" value={periodoFim} onChange={e => setPeriodoFim(e.target.value)} />
        </div>
        <Btn onClick={() => { setPeriodoInicio(""); setPeriodoFim(""); }} outline color={GRAY} small>↺ Limpar</Btn>
        <Btn onClick={() => setShowRelatorio(true)} color={GOLD} small>📄 Gerar Resumo</Btn>
        <Btn onClick={exportarExcel} color={GREEN} small>📥 Baixar Excel</Btn>
        <ImportBtn onChange={importarExcel} />
      </div>

      {(periodoInicio || periodoFim) && (
        <div style={{ background: "#fef9ec", border: `1px solid ${GOLD}`, borderRadius: 8, padding: "8px 14px", marginBottom: 16, fontSize: 12.5, color: "#92400e", fontWeight: 600 }}>
          🔍 Filtro ativo: {fmtDate(periodoInicio) || "Início"} até {fmtDate(periodoFim) || "hoje"}
        </div>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 12, marginBottom: 20 }}>
        <Card label="Alimentos Entrados" value={fmtNum(stats.alim.entQty)} color={GREEN} sub="no período" />
        <Card label="Alimentos Saídos"   value={fmtNum(stats.alim.saiQty)} color={RED} sub="no período" />
        <Card label="Receita Bazar"      value={fmtMoney(stats.bazar.entVal)} color={GREEN} sub="no período" />
        <Card label="Despesas Bazar"     value={fmtMoney(stats.bazar.saiVal)} color={RED} sub="no período" />
        <Card label="Saldo Bazar"        value={fmtMoney(stats.bazar.entVal - stats.bazar.saiVal)} color={GOLD} sub="no período" />
        <Card label="Roupas Recebidas"   value={`${fmtNum(stats.roupas.recSac)} sac. / ${fmtNum(stats.roupas.recKg)} kg`} color={BLUE} sub="no período" />
        <Card label="Roupas Doadas"      value={`${fmtNum(stats.roupas.doaSac)} sac. / ${fmtNum(stats.roupas.doaKg)} kg`} color={GREEN} sub="no período" />
      </div>

      {barData.length > 0 && (
        <Section title="Movimentação Mensal de Alimentos">
          <ResponsiveContainer width="100%" height={240}>
            <BarChart data={barData} barGap={4}>
              <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
              <XAxis dataKey="mes" tick={{ fontSize: 12, fill: GRAY }} />
              <YAxis tick={{ fontSize: 11, fill: GRAY }} />
              <Tooltip contentStyle={{ borderRadius: 8, fontSize: 13 }} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              <Bar dataKey="Entradas" fill={GREEN} radius={[4,4,0,0]} />
              <Bar dataKey="Saídas" fill={RED} radius={[4,4,0,0]} />
            </BarChart>
          </ResponsiveContainer>
        </Section>
      )}

      {bazarBarData.length > 0 && (
        <Section title="Movimentação Financeira do Bazar">
          <ResponsiveContainer width="100%" height={220}>
            <BarChart data={bazarBarData} barGap={4}>
              <CartesianGrid strokeDasharray="3 3" stroke="#f0f0f0" />
              <XAxis dataKey="mes" tick={{ fontSize: 12, fill: GRAY }} />
              <YAxis tick={{ fontSize: 11, fill: GRAY }} tickFormatter={v => `R$${v}`} />
              <Tooltip formatter={v => fmtMoney(v)} contentStyle={{ borderRadius: 8, fontSize: 13 }} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              <Bar dataKey="Receita" fill={GREEN} radius={[4,4,0,0]} />
              <Bar dataKey="Despesa" fill={RED} radius={[4,4,0,0]} />
            </BarChart>
          </ResponsiveContainer>
        </Section>
      )}

      {pieData.length > 0 && (
        <Section title="Distribuição do Estoque por Alimento (Top 9)">
          <ResponsiveContainer width="100%" height={300}>
            <PieChart>
              <Pie data={pieData} cx="50%" cy="50%" outerRadius={110} dataKey="value" nameKey="name"
                label={({ name, percent }) => percent > 0.05 ? `${name.split(" ")[0]} ${(percent * 100).toFixed(0)}%` : ""}>
                {pieData.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
              </Pie>
              <Tooltip formatter={(v, n) => [fmtNum(v), n]} contentStyle={{ borderRadius: 8, fontSize: 13 }} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
            </PieChart>
          </ResponsiveContainer>
        </Section>
      )}

      {barData.length === 0 && bazarBarData.length === 0 && pieData.length === 0 && (
        <div style={{ background: WHITE, borderRadius: 12, padding: 48, textAlign: "center", boxShadow: "0 2px 8px rgba(0,0,0,0.07)", color: LGRAY }}>
          <div style={{ fontSize: 52, marginBottom: 12 }}>📊</div>
          <div style={{ fontSize: 16, fontWeight: 700, color: GRAY, marginBottom: 6 }}>Nenhum dado para exibir</div>
          <div style={{ fontSize: 13 }}>Faça lançamentos para visualizar os gráficos.</div>
        </div>
      )}
    </>
  );

  // ═══ TAB: CADASTROS ═══
  const TabCadastros = () => (
    <Section title={`Alimentos Cadastrados — ${allFoods.length} no total`}
      action={<Btn onClick={() => setShowAddFood(true)} color={GREEN} small>+ Adicionar Alimento</Btn>}>
      <Divider label="Pré-definidos do sistema" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(185px, 1fr))", gap: 6, marginBottom: 16 }}>
        {FOODS_DEFAULT.slice().sort().map((f, i) => (
          <div key={i} style={{ padding: "7px 12px", background: "#f1f5f9", borderRadius: 8, fontSize: 12.5, color: NAVY, border: "1px solid #e2e8f0" }}>{f}</div>
        ))}
      </div>
      {customFoods.length > 0 ? (
        <>
          <Divider label="Alimentos personalizados" />
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(185px, 1fr))", gap: 6 }}>
            {customFoods.slice().sort().map((f, i) => (
              <div key={i} style={{ padding: "7px 12px", background: "#ecfdf5", borderRadius: 8, fontSize: 12.5, color: NAVY, border: "1px solid #a7f3d0", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <span>{f}</span>
                <button onClick={() => { if (window.confirm(`Remover "${f}" da lista?`)) setCustomFoods(p => p.filter(x => x !== f)); }}
                  style={{ background: "none", border: "none", color: RED, cursor: "pointer", fontSize: 13, fontWeight: 800, lineHeight: 1 }}>✕</button>
              </div>
            ))}
          </div>
        </>
      ) : (
        <div style={{ background: "#f8fafc", borderRadius: 8, padding: "14px 16px", fontSize: 13, color: LGRAY, fontStyle: "italic", textAlign: "center" }}>
          Nenhum alimento personalizado ainda. Clique em "+ Adicionar Alimento".
        </div>
      )}
    </Section>
  );

  // ═══ MODAL: RELATÓRIO ═══
  const ModalRelatorio = () => (
    <Modal title="📄 We Care — Resumo do Período" onClose={() => setShowRelatorio(false)} wide>
      <div style={{ background: "#f8fafc", borderRadius: 8, padding: "8px 14px", fontSize: 12.5, color: GRAY, marginBottom: 20, fontWeight: 600 }}>
        {periodoInicio || periodoFim
          ? `Período: ${fmtDate(periodoInicio) || "Início"} até ${fmtDate(periodoFim) || "hoje"}`
          : "Período: Todo o histórico registrado"}
      </div>
      <Divider label="🥫 Alimentos" />
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 16 }}>
        <Card label="Total de Entradas" value={fmtNum(stats.alim.entQty)} color={GREEN} />
        <Card label="Total de Saídas" value={fmtNum(stats.alim.saiQty)} color={RED} />
      </div>
      <Divider label="🛍️ Bazar" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 10, marginBottom: 16 }}>
        <Card label="Receita" value={fmtMoney(stats.bazar.entVal)} color={GREEN} />
        <Card label="Despesas" value={fmtMoney(stats.bazar.saiVal)} color={RED} />
        <Card label="Saldo" value={fmtMoney(stats.bazar.entVal - stats.bazar.saiVal)} color={GOLD} />
      </div>
      <Divider label="👗 Roupas" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(2,1fr)", gap: 10, marginBottom: 16 }}>
        <Card label="Recebidas — Sacolas" value={fmtNum(stats.roupas.recSac, "sac.")} color={BLUE} />
        <Card label="Recebidas — Kg" value={fmtNum(stats.roupas.recKg, "kg")} color={BLUE} />
        <Card label="Doadas — Sacolas" value={fmtNum(stats.roupas.doaSac, "sac.")} color={GREEN} />
        <Card label="Doadas — Kg" value={fmtNum(stats.roupas.doaKg, "kg")} color={GREEN} />
      </div>
      {estoqueMap.length > 0 && (
        <>
          <Divider label="📦 Estoque Atual" />
          <Table cols={["Alimento", "Saldo", "Unidade", "Vencimento", "Status"]}
            rows={estoqueMap.slice().sort((a, b) => b.saldo - a.saldo).map(x => [
              x.alimento,
              <strong style={{ color: x.saldo > 0 ? GREEN : RED }}>{fmtNum(x.saldo)}</strong>,
              x.unidade, fmtDate(x.vencimento), <StatusBadge status={expiryStatus(x.vencimento)} />
            ])} />
        </>
      )}
      <div style={{ marginTop: 20, display: "flex", gap: 10 }}>
        <div style={{ flex: 1 }}><Btn onClick={exportarExcel} color={GREEN} full>📥 Baixar Excel Completo</Btn></div>
        <Btn onClick={() => setShowRelatorio(false)} outline color={NAVY}>Fechar</Btn>
      </div>
    </Modal>
  );

  // ─── LAYOUT ───
  return (
    <div style={{ fontFamily: "'Segoe UI', 'Inter', sans-serif", background: BG, minHeight: "100vh" }}>
      <div style={{ background: `linear-gradient(135deg, #0f2744 0%, ${NAVY} 60%, #1e4d7b 100%)`, padding: "16px 28px", color: WHITE, boxShadow: "0 4px 16px rgba(0,0,0,0.25)" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 16 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 16 }}>
            <img src={process.env.PUBLIC_URL + "/logo-wecare.png"} alt="We Care"
              style={{ width: 62, height: 62, borderRadius: "50%", flexShrink: 0, boxShadow: "0 2px 10px rgba(0,0,0,0.3)" }} />
            <div>
              <h1 style={{ margin: 0, fontSize: 26, fontWeight: 900, letterSpacing: 0.5, lineHeight: 1 }}>
                we <span style={{ color: GOLD }}>care</span>
              </h1>
              <div style={{ fontSize: 12.5, color: "rgba(255,255,255,0.75)", fontWeight: 600, fontStyle: "italic", marginTop: 3 }}>
                Nós nos importamos.
              </div>
              <div style={{ fontSize: 10, color: GOLD, fontWeight: 800, marginTop: 5, textTransform: "uppercase", letterSpacing: 1.5 }}>
                Gestão de Estoque · Bazar Social
              </div>
            </div>
          </div>
          <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 8 }}>
            <div style={{ fontSize: 11, color: "rgba(255,255,255,0.6)" }}>
              {new Date().toLocaleDateString("pt-BR", { weekday: "long", day: "numeric", month: "long", year: "numeric" })}
            </div>
            <Btn onClick={exportarExcel} color={GOLD} small>📥 Baixar Tudo (Excel)</Btn>
          </div>
        </div>
      </div>

      <div style={{ background: WHITE, borderBottom: "2px solid #e8ecf0", overflowX: "auto" }}>
        <div style={{ display: "flex", minWidth: "max-content" }}>
          {TABS.map(t => (
            <button key={t.key} onClick={() => setTab(t.key)} style={{
              padding: "13px 20px", border: "none", background: "transparent", cursor: "pointer",
              fontSize: 13, fontWeight: tab === t.key ? 800 : 500, color: tab === t.key ? NAVY : GRAY,
              whiteSpace: "nowrap", fontFamily: "inherit",
              borderBottom: tab === t.key ? `3px solid ${GOLD}` : "3px solid transparent"
            }}>{t.label}</button>
          ))}
        </div>
      </div>

      <div style={{ padding: "20px 16px", maxWidth: 980, margin: "0 auto" }}>
        {tab === "lancamentos" && TabLancamentos()}
        {tab === "bazar" && TabBazar()}
        {tab === "roupas" && TabRoupas()}
        {tab === "estoque" && TabEstoque()}
        {tab === "dashboard" && TabDashboard()}
        {tab === "cadastros" && TabCadastros()}
      </div>

      {toast && (
        <div style={{ position: "fixed", bottom: 24, right: 24, background: toast.type === "error" ? RED : "#166534", color: WHITE, padding: "12px 20px", borderRadius: 10, fontSize: 13.5, fontWeight: 600, zIndex: 2000, boxShadow: "0 6px 20px rgba(0,0,0,0.25)", maxWidth: 340 }}>
          {toast.msg}
        </div>
      )}

      {showAddFood && (
        <Modal title="➕ Adicionar Novo Alimento" onClose={() => { setShowAddFood(false); setNewFood(""); }}>
          <Field label="Nome do Alimento">
            <input style={inp} value={newFood} autoFocus onChange={e => setNewFood(e.target.value)} onKeyDown={e => e.key === "Enter" && addFood()} placeholder="Ex: Canjica, Amendoim, Tapioca..." />
          </Field>
          <div style={{ fontSize: 12, color: LGRAY, marginBottom: 16 }}>Pressione Enter ou clique para confirmar.</div>
          <div style={{ display: "flex", gap: 10 }}>
            <div style={{ flex: 1 }}><Btn onClick={addFood} color={GREEN} full>✓ Confirmar</Btn></div>
            <Btn onClick={() => { setShowAddFood(false); setNewFood(""); }} outline color={GRAY}>Cancelar</Btn>
          </div>
        </Modal>
      )}

      {confirmDel && (
        <Modal title="⚠️ Confirmar Exclusão" onClose={() => setConfirmDel(null)}>
          <p style={{ fontSize: 14, color: "#374151", lineHeight: 1.6, marginTop: 0 }}>
            Tem certeza que deseja excluir este registro?<br />
            <strong style={{ color: NAVY }}>{confirmDel.label}</strong>
          </p>
          <p style={{ fontSize: 12.5, color: RED, fontWeight: 600 }}>Esta ação não pode ser desfeita.</p>
          <div style={{ display: "flex", gap: 10, marginTop: 18 }}>
            <div style={{ flex: 1 }}><Btn onClick={doDelete} color={RED} full>🗑 Sim, Excluir</Btn></div>
            <Btn onClick={() => setConfirmDel(null)} outline color={GRAY}>Cancelar</Btn>
          </div>
        </Modal>
      )}

      {showRelatorio && ModalRelatorio()}

      <div style={{ textAlign: "center", padding: "24px 16px 32px", color: LGRAY, fontSize: 12 }}>
        <div style={{ fontWeight: 800, color: NAVY, letterSpacing: 1, marginBottom: 2 }}>
          we <span style={{ color: GOLD }}>care</span> · Nós nos importamos.
        </div>
        Sistema de Gestão de Estoque — Bazar Social
      </div>
    </div>
  );
}
