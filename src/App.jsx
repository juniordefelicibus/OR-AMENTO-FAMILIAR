import React, { useState, useEffect, useMemo, useCallback, useRef } from "react";
import {
  LayoutDashboard, Tags, History as HistoryIcon, Settings, LogOut, Sun, Moon,
  ChevronLeft, ChevronRight, Plus, Pencil, Trash2, Power, Search, User as UserIcon,
  Eye, EyeOff, TrendingUp, TrendingDown, PiggyBank, Landmark, Target, Calendar,
  Wallet, Receipt, BarChart3, Lock, Mail, ArrowRight, X, Check, Menu, ShieldCheck,
  LineChart as LineChartIcon, CreditCard, Repeat, CheckCircle2, Ban, ArrowUpCircle,
  ArrowDownCircle, CalendarClock, SlidersHorizontal, ArrowLeftRight, StickyNote, PartyPopper, AlertTriangle, ImagePlus, Bell,
  FileSpreadsheet, FileText, Printer, Upload, Percent, DollarSign, Coins, Wand2, RefreshCw, Loader2, ArrowUpDown, ArrowUp, ArrowDown, SearchX,
  Car, Wrench, ClipboardList, Gauge, Paperclip, Image as ImageIcon, Download, Fuel, Package,
  ShoppingCart, Lightbulb, Flame, Clock, RotateCcw, Copy
} from "lucide-react";
import {
  ResponsiveContainer, BarChart, Bar, LineChart, Line, PieChart, Pie, Cell,
  XAxis, YAxis, CartesianGrid, Tooltip, Legend, AreaChart, Area, RadialBarChart, RadialBar, PolarAngleAxis, ComposedChart, LabelList, ReferenceLine
} from "recharts";
import * as XLSX from "xlsx";
import { createClient } from "@supabase/supabase-js";

/* ============================================================
   TOKENS — identidade visual "Painel de Análise"
   Paleta: superfícies neutras + azul (receita/primário) + laranja (despesa)
   — mesma paleta validada (contraste + daltonismo) do módulo Analista Financeiro.
   Tipografia: fonte do sistema (system-ui) — sem fontes externas, mais rápida e moderna.
   ============================================================ */
const FONT_STACK = "system-ui, -apple-system, 'Segoe UI', sans-serif";
const FONT_MONO = "ui-monospace, 'SF Mono', 'Cascadia Code', Consolas, monospace";

/* Meta ideal de alocação da receita por categoria (regra de orçamento pessoal do usuário: 50% Fixo /
   30% Variável / 10% Lazer / 10% Investimentos) — usada só como referência visual no Analista Financeiro,
   comparando contra as categorias reais cadastradas em "Categorias" (nome comparado sem acento/maiúsculas,
   pra casar "Variável", "VARIAVEL", "variável" etc.). Categorias sem nome correspondente aqui simplesmente
   não mostram a barra/percentual "ideal". */
const METAS_IDEAIS_CATEGORIA = { FIXO: 50, VARIAVEL: 30, LAZER: 10, INVESTIMENTOS: 10 };
const normalizarNomeCategoria = (s) => (s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase().trim();

const THEME = {
  light: {
    bg: "#F4F4F2", surface: "#FCFCFB", surfaceAlt: "#EEF0ED", border: "#E1E0D9",
    text: "#0B0B0B", textMuted: "#5C5B56", primary: "#2A78D6", primaryText: "#FFFFFF",
    accent: "#B8862E", danger: "#EB6834", sidebarBg: "#14161A", sidebarText: "#E4E4E1",
    sidebarMuted: "#93938D", mode: "light", sidebarActiveText: "#FFFFFF", sidebarActiveBg: "rgba(255,255,255,0.08)", sidebarLine: "rgba(255,255,255,0.1)", shadow: "0 1px 2px rgba(11,11,11,0.06), 0 8px 24px rgba(11,11,11,0.05)"
  },
  dark: {
    bg: "#0D0D0D", surface: "#1A1A19", surfaceAlt: "#222220", border: "#2C2C2A",
    text: "#FFFFFF", textMuted: "#C3C2B7", primary: "#3987E5", primaryText: "#FFFFFF",
    accent: "#D9A94B", danger: "#D95926", sidebarBg: "#0E0E10", sidebarText: "#E4E4E1",
    sidebarMuted: "#8A8A85", mode: "dark", sidebarActiveText: "#FFFFFF", sidebarActiveBg: "rgba(255,255,255,0.08)", sidebarLine: "rgba(255,255,255,0.1)", shadow: "0 1px 2px rgba(0,0,0,0.3), 0 8px 24px rgba(0,0,0,0.35)"
  }
};

const fmtBRL = (v) =>
  (Number(v) || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });

/* ---------- Aparência (Configurações): letras maiúsculas e cores personalizadas ---------- */
const APARENCIA_PADRAO = { maiusculas: true, corFonte: "", corMenu: "", corFonteMenu: "", corDestaque: "", raio: "padrao", sombra: "padrao", zoom: 100, fonte: "padrao", cardsOcultos: [] };
/* Cards do Dashboard que podem ser ocultados (Configurações → Aparência) */
const CARDS_PAINEL = [
  ["Resumo do mês", [["resultado", "Resultado do Mês"], ["receitas", "Receitas do Mês"], ["despesas", "Despesas do Mês"], ["saldoContas", "Saldo Total das Contas"], ["investido", "Patrimônio Investido"]]],
  ["Avisos", [["manutencao", "Manutenção de veículos"], ["fixas", "Despesas fixas terminando"], ["metaAtual", "Meta x Atual"], ["acimaMeta", "Acima da meta / categorias acima do planejado"]]],
  ["Dia a dia", [["lancamentos", "Lançamentos"], ["pendencias", "Pendências"], ["anotacoes", "Anotações"], ["saldoConta", "Saldo por Conta"], ["lembretesSemana", "Lembretes da Semana"]]],
  ["Análises", [["receitasDespesas", "Receitas e Despesas (ano)"], ["pctDespesas", "% Despesas em relação às Receitas"], ["planejado", "Realizado vs Planejado"], ["cartoes", "Cartões de Crédito"], ["pctCategoria", "% por Categoria"], ["detalhamento", "Detalhamento por Categoria"], ["metas", "Metas Financeiras"]]]
];
const LINHAS_PAINEL = [["receitasDespesas", "pctDespesas"], ["planejado", "cartoes"], ["pctCategoria", "detalhamento"]];
const FONTES_UI = { padrao: FONT_STACK, sistema: "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif", classica: "Georgia, 'Times New Roman', serif", moderna: "'Trebuchet MS', 'Segoe UI', Verdana, sans-serif" };
const getAparencia = (db) => ({ ...APARENCIA_PADRAO, ...((db && db.aparencia) || {}) });
let CAIXA_ALTA = true; // atualizado pelo App a cada render; lido nos campos de texto na hora da digitação
const aplicaCaixa = (v) => (CAIXA_ALTA ? String(v ?? "").toUpperCase() : String(v ?? ""));
const hexOk = (c) => /^#[0-9a-f]{6}$/i.test(c || "");
const hexRGB = (h) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
const rgbHex = (a) => "#" + a.map((v) => Math.round(Math.max(0, Math.min(255, v))).toString(16).padStart(2, "0")).join("");
const mixHex = (a, b, w) => { const x = hexRGB(a), y = hexRGB(b); return rgbHex(x.map((v, i) => v * (1 - w) + y[i] * w)); };
const luminanciaHex = (h) => {
  const [r, g, b] = hexRGB(h).map((v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};
const contrasteHex = (a, b) => { const l1 = luminanciaHex(a), l2 = luminanciaHex(b); return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05); };
/* Tema final = tema claro/escuro + as cores escolhidas pela pessoa. Sem escolha, nada muda no visual. */
function buildTheme(nome, ap) {
  const base = THEME[nome] || THEME.light;
  const a = ap || {};
  const t = { ...base };
  if (hexOk(a.corFonte)) { t.text = a.corFonte; t.textMuted = mixHex(a.corFonte, base.surface, 0.38); }
  if (hexOk(a.corMenu)) {
    const clara = luminanciaHex(a.corMenu) > 0.45;
    t.sidebarBg = a.corMenu;
    t.sidebarText = clara ? "#1B1D21" : "#E4E4E1";
    t.sidebarActiveText = clara ? "#000000" : "#FFFFFF";
    t.sidebarActiveBg = clara ? "rgba(0,0,0,0.08)" : "rgba(255,255,255,0.08)";
    t.sidebarLine = clara ? "rgba(0,0,0,0.12)" : "rgba(255,255,255,0.1)";
  }
  if (hexOk(a.corFonteMenu)) { t.sidebarText = a.corFonteMenu; t.sidebarActiveText = a.corFonteMenu; }
  if (hexOk(a.corMenu) || hexOk(a.corFonteMenu)) t.sidebarMuted = mixHex(t.sidebarText, t.sidebarBg, 0.45);
  if (hexOk(a.corDestaque)) { t.primary = a.corDestaque; t.primaryText = luminanciaHex(a.corDestaque) > 0.55 ? "#0B0B0B" : "#FFFFFF"; }
  if (a.sombra === "nenhuma") t.shadow = "none";
  else if (a.sombra === "forte") t.shadow = base.mode === "dark" ? "0 2px 4px rgba(0,0,0,0.4), 0 14px 34px rgba(0,0,0,0.5)" : "0 2px 4px rgba(11,11,11,0.08), 0 14px 34px rgba(11,11,11,0.13)";
  return t;
}

const nowISO = () => new Date().toISOString();
const uid = () => Math.random().toString(36).slice(2, 10);

/* Saldo da meta = saldo real da caixinha (último registro do banco) + aportes/retiradas feitos depois dele.
   Sem nenhum registro, vale a soma dos movimentos (comportamento anterior). */
const fluxoMetaMov = (movs) => movs.reduce((s, m) => s + (m.tipo === "aporte" ? (Number(m.valor) || 0) : -(Number(m.valor) || 0)), 0);
/* Um movimento só altera o saldo registrado se veio depois dele: data posterior, ou mesma data e lançado depois. */
const movimentoApos = (m, registro) => m.data > registro.data || (m.data === registro.data && (m.criadoEm || "") > (registro.criadoEm || ""));
function registrosMeta(meta) {
  return [...(meta.registros || [])].sort((a, b) => (a.data || "").localeCompare(b.data || ""));
}
function estimativaSaldoMeta(meta, dataLimite) {
  const dh = new Date();
  const limite = dataLimite || `${dh.getFullYear()}-${String(dh.getMonth() + 1).padStart(2, "0")}-${String(dh.getDate()).padStart(2, "0")}`;
  const movs = meta.movimentos || [];
  const regs = registrosMeta(meta).filter((r) => r.data && r.data <= limite);
  const ultimo = regs.length ? regs[regs.length - 1] : null;
  if (!ultimo) return { saldo: fluxoMetaMov(movs), estimado: false, dataRegistro: null, fluxo: 0 };
  const depois = movs.filter((m) => m.data && movimentoApos(m, ultimo) && m.data <= limite);
  const fluxo = fluxoMetaMov(depois);
  return { saldo: (Number(ultimo.saldo) || 0) + fluxo, estimado: depois.length > 0, dataRegistro: ultimo.data, fluxo };
}
function saldoMeta(meta) {
  return estimativaSaldoMeta(meta).saldo;
}
/* Rendimento acumulado = saldo da caixinha − (aportes − retiradas até hoje). Só existe com algum saldo registrado. */
function rendimentoMeta(meta) {
  const est = estimativaSaldoMeta(meta);
  if (!est.dataRegistro) return null;
  const d = new Date();
  const hoje = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  const liquido = fluxoMetaMov((meta.movimentos || []).filter((m) => m.data && m.data <= hoje));
  const valor = est.saldo - liquido;
  return { valor, pct: liquido > 0 ? (valor / liquido) * 100 : null };
}
/* Variação entre os dois últimos saldos registrados, descontando aportes/retiradas feitos entre eles. */
function variacaoMeta(meta) {
  const regs = registrosMeta(meta);
  if (regs.length < 2) return null;
  const a = regs[regs.length - 2], b = regs[regs.length - 1];
  const fluxo = fluxoMetaMov((meta.movimentos || []).filter((m) => m.data && movimentoApos(m, a) && !movimentoApos(m, b)));
  const ganho = (Number(b.saldo) || 0) - (Number(a.saldo) || 0) - fluxo;
  const base = Number(a.saldo) || 0;
  return { ganho, pct: base > 0 ? (ganho / base) * 100 : null, de: a.data, ate: b.data };
}
/* Aportes previstos: do mês do 1º aporte até o mês da data alvo, contando os dois extremos.
   - 1º aporte informado (AAAA-MM): vale esse mês; se já passou, a contagem começa no mês atual.
   - sem 1º aporte: começa no mês que vem (comportamento anterior das metas antigas). */
function intervaloAportesMeta(meta, hoje = new Date()) {
  if (!meta || !meta.dataAlvo) return null;
  const mesAtual = hoje.getFullYear() * 12 + hoje.getMonth();
  const pa = /^(\d{4})-(\d{2})/.exec(meta.primeiroAporte || "");
  const inicio = Math.max(pa ? Number(pa[1]) * 12 + Number(pa[2]) - 1 : mesAtual + 1, mesAtual);
  const [ya, ma] = meta.dataAlvo.split("-").map(Number);
  const fim = ya * 12 + (ma - 1);
  const iso = (n) => `${Math.floor(n / 12)}-${String((n % 12) + 1).padStart(2, "0")}`;
  return { meses: fim - inicio + 1, inicio: iso(inicio), fim: iso(fim) };
}
const rotuloMesISO = (iso) => { const [a, m] = String(iso).split("-").map(Number); return `${MESES[m - 1].toLowerCase()}/${a}`; };
function mesesRestantesMeta(dataAlvo, primeiroAporte, hoje) {
  const r = intervaloAportesMeta({ dataAlvo, primeiroAporte }, hoje);
  return r ? r.meses : null;
}
function valorSugeridoMeta(meta, hoje) {
  const saldo = saldoMeta(meta);
  const restante = Math.max(0, (Number(meta.valorAlvo) || 0) - saldo);
  const meses = mesesRestantesMeta(meta.dataAlvo, meta.primeiroAporte, hoje);
  if (meses === null || meses <= 0) return restante;
  return restante / meses;
}

/* Saldo real da conta = saldo inicial informado no cadastro + receitas concluídas − despesas concluídas vinculadas a ela */
function saldoConta(conta, transacoes) {
  const inicial = Number(conta.saldoAtual) || 0;
  const movimentos = (transacoes || [])
    .filter((tx) => tx.status === "concluido" && tx.origemTipo === "conta" && tx.origemId === conta.id)
    .reduce((s, tx) => s + (tx.tipo === "Receita" ? (Number(tx.valor) || 0) : -(Number(tx.valor) || 0)), 0);
  return inicial + movimentos;
}

/* Cartões de crédito */
function despesasCartao(cartao, transacoes) {
  return (transacoes || []).filter((tx) => tx.tipo === "Despesa" && tx.origemTipo === "cartao" && tx.origemId === cartao.id);
}

/* Valor planejado de uma categoria num mês/ano específico.
   Planejamento Fixo repete o mesmo valor todo mês. Planejamento Variável usa o valor daquele mês em
   valoresPorMes; se aquele mês não tiver valor definido, cai no valorPlanejado (padrão/base) como fallback. */
function planejadoNoMes(orcamento, ano, mes, receitaMes) {
  if (!orcamento) return 0;
  // Orçamento em % da receita: planejado = % do mês × receita do mês
  if (orcamento.unidade === "percentual") {
    const pct = pctNoMes(orcamento, ano, mes);
    return pct != null && receitaMes > 0 ? receitaMes * (pct / 100) : 0;
  }
  if (orcamento.modo === "variavel") {
    const chave = `${ano}-${String(mes + 1).padStart(2, "0")}`;
    const doMes = orcamento.valoresPorMes ? orcamento.valoresPorMes[chave] : undefined;
    return doMes !== undefined ? (Number(doMes) || 0) : (Number(orcamento.valorPlanejado) || 0);
  }
  return Number(orcamento.valorPlanejado) || 0;
}
/* % definido num orçamento percentual pra um mês. Fixo = mesmo % todo mês; Variável = % do mês em
   pctPorMes, caindo no pctPlanejado quando aquele mês não tiver % próprio. */
function pctNoMes(orcamento, ano, mes) {
  if (!orcamento || orcamento.unidade !== "percentual") return null;
  if (orcamento.modo === "variavel") {
    const chave = `${ano}-${String(mes + 1).padStart(2, "0")}`;
    const doMes = orcamento.pctPorMes ? orcamento.pctPorMes[chave] : undefined;
    if (doMes !== undefined && doMes !== null && doMes !== "") return Number(doMes) || 0;
  }
  const base = orcamento.pctPlanejado;
  return base !== undefined && base !== null && base !== "" ? (Number(base) || 0) : null;
}
/* Receita do mês — mesmo filtro do Dashboard (ignora canceladas e o lançamento de pagamento de fatura) */
function receitaDoMes(transacoes, ano, mes, ignorarId) {
  return (transacoes || [])
    .filter((tx) => tx.id !== ignorarId && tx.tipo === "Receita" && tx.status !== "cancelado" && !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura) && tx.data)
    .filter((tx) => { const [y, m] = tx.data.split("-").map(Number); return y === ano && (m - 1) === mes; })
    .reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
}
/* Meta efetiva de uma categoria num mês — fonte ÚNICA usada pelo Planejamento, banner Meta x Atual,
   card Realizado vs Planejado, alerta da Nova Transação e gráfico do Analista:
   1) meta % definida na aba Planejamento
   2) sem isso, meta padrão 50/30/10/10 pra categorias Fixo/Variável/Lazer/Investimentos
   3) sem isso, valor antigo em R$ (orçamentos cadastrados antes da mudança pra %)
   Retorna { pct, origem: "definida"|"padrao"|"valor", planejado } ou null. */
function metaEfetivaCategoria(db, categoriaId, ano, mes, receitaMes) {
  const orc = (db.orcamentos || []).find((o) => o.categoriaId === categoriaId && o.status === "ativo");
  const pctDefinido = pctNoMes(orc, ano, mes);
  if (pctDefinido != null) return { pct: pctDefinido, origem: "definida", planejado: receitaMes > 0 ? receitaMes * (pctDefinido / 100) : 0 };
  const cat = (db.categorias || []).find((c) => c.id === categoriaId);
  const pctPadrao = cat ? METAS_IDEAIS_CATEGORIA[normalizarNomeCategoria(cat.nome)] : undefined;
  if (pctPadrao != null) return { pct: pctPadrao, origem: "padrao", planejado: receitaMes > 0 ? receitaMes * (pctPadrao / 100) : 0 };
  if (orc) {
    const valor = planejadoNoMes(orc, ano, mes, receitaMes);
    if (valor > 0) return { pct: receitaMes > 0 ? (valor / receitaMes) * 100 : null, origem: "valor", planejado: valor };
  }
  return null;
}
/* Janela (início excl., fim incl.) da fatura atualmente em aberto, com base no dia de fechamento do cartão.
   Sem dia de fechamento cadastrado, retorna null — nesse caso não dá pra segmentar por ciclo. */
function cicloFaturaAtual(cartao, hoje = new Date()) {
  if (!cartao.diaFechamento) return null;
  const dia = Number(cartao.diaFechamento);
  const toISO = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  const fechamentoEsteMes = new Date(hoje.getFullYear(), hoje.getMonth(), dia);
  let inicio, fim;
  if (hoje <= fechamentoEsteMes) {
    fim = fechamentoEsteMes;
    inicio = new Date(hoje.getFullYear(), hoje.getMonth() - 1, dia);
  } else {
    inicio = fechamentoEsteMes;
    fim = new Date(hoje.getFullYear(), hoje.getMonth() + 1, dia);
  }
  return { inicio: toISO(inicio), fim: toISO(fim) };
}
/* Despesas pendentes do cartão que pertencem à fatura em aberto agora (exclui parcelas futuras de meses seguintes) */
function despesasFaturaAtual(cartao, transacoes, refData) {
  const pendentes = despesasCartao(cartao, transacoes).filter((tx) => tx.status === "pendente");
  const ciclo = cicloFaturaAtual(cartao, refData);
  if (!ciclo) return pendentes; // sem dia de fechamento cadastrado: mantém comportamento antigo (soma tudo)
  return pendentes.filter((tx) => tx.data && tx.data > ciclo.inicio && tx.data <= ciclo.fim);
}
function faturaAbertaCartao(cartao, transacoes, refData) {
  return despesasFaturaAtual(cartao, transacoes, refData).reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
}
/* Soma das parcelas pendentes já cadastradas que NÃO entram na fatura em aberto agora — datadas depois do
   próximo fechamento, então só vão aparecer numa fatura futura. Mostrado à parte pra essas pendências não
   parecerem "sumidas" quando o card só exibe o valor da fatura atual. */
function totalParcelasFuturasCartao(cartao, transacoes, refData) {
  const todasPendentes = despesasCartao(cartao, transacoes).filter((tx) => tx.status === "pendente");
  const idsFaturaAtual = new Set(despesasFaturaAtual(cartao, transacoes, refData).map((tx) => tx.id));
  return todasPendentes.filter((tx) => !idsFaturaAtual.has(tx.id)).reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
}
/* Janela (início excl., fim incl.) da fatura que FECHA no mês/ano informados — usada pelo seletor de mês do Painel.
   Diferente de cicloFaturaAtual: aqui o mês/ano já dizem exatamente qual fatura mostrar, sem precisar simular "hoje". */
function cicloFaturaMes(cartao, ano, mes) {
  if (!cartao.diaFechamento) return null;
  const dia = Number(cartao.diaFechamento);
  const toISO = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  return { inicio: toISO(new Date(ano, mes - 1, dia)), fim: toISO(new Date(ano, mes, dia)) };
}
function faturaMesCartao(cartao, transacoes, ano, mes) {
  const ciclo = cicloFaturaMes(cartao, ano, mes);
  const pendentes = despesasCartao(cartao, transacoes).filter((tx) => tx.status === "pendente");
  const doMes = ciclo ? pendentes.filter((tx) => tx.data && tx.data > ciclo.inicio && tx.data <= ciclo.fim) : pendentes;
  return doMes.reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
}
function proximaDataDoMes(dia) {
  if (!dia) return null;
  const hoje = new Date();
  let candidato = new Date(hoje.getFullYear(), hoje.getMonth(), Number(dia));
  if (candidato < new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate())) {
    candidato = new Date(hoje.getFullYear(), hoje.getMonth() + 1, Number(dia));
  }
  return `${candidato.getFullYear()}-${String(candidato.getMonth() + 1).padStart(2, "0")}-${String(candidato.getDate()).padStart(2, "0")}`;
}
function faturasFechadasCartao(cartao, transacoes) {
  const pagas = despesasCartao(cartao, transacoes).filter((tx) => tx.status === "concluido");
  const mapa = new Map();
  pagas.forEach((tx) => {
    const ref = (tx.dataBaixa || tx.data || "").slice(0, 7); // YYYY-MM
    if (!ref) return;
    mapa.set(ref, (mapa.get(ref) || 0) + (Number(tx.valor) || 0));
  });
  return Array.from(mapa.entries()).sort((a, b) => b[0].localeCompare(a[0])).map(([mes, total]) => ({ mes, total }));
}

/* Ao pagar uma fatura de cartão, as despesas do cartão em si NÃO debitam a conta (origemTipo continua "cartao").
   Esta função monta a transação de débito na conta pagadora, para que saldoConta() reflita o dinheiro que saiu.
   O grupoPagamentoFatura liga o débito às despesas quitadas: se o débito for excluído depois, dá pra reabrir essas despesas. */
/* Despesa fixa: mesmo valor repetido todo mês (aluguel, mensalidades…). Cada mês é um lançamento independente do mesmo grupo. */
function gerarDespesaFixa(form) {
  const meses = Math.max(2, Math.min(60, Number(form.mesesFixa) || 2));
  const grupoId = uid();
  const transacoes = Array.from({ length: meses }, (_, i) => ({
    id: uid(), tipo: "Despesa",
    descricao: `${form.descricao} (${i + 1}/${meses})`,
    valor: Number(form.valor), data: addMonthsISO(form.data, i),
    origemTipo: form.origemTipo, origemId: form.origemId,
    categoriaId: form.categoriaId, subcategoriaId: form.subcategoriaId,
    recorrencia: "Mensal", ocorrenciaAtual: i + 1, ocorrenciaTotal: meses, fixa: true, grupoParcelamento: grupoId,
    dataInclusao: null, dataRecebimento: null,
    status: i === 0 ? (form.statusInicial || "pendente") : "pendente",
    dataBaixa: i === 0 ? form.dataBaixa : null,
    contaPagamentoId: i === 0 ? form.contaPagamentoId : null
  }));
  return { grupoId, meses, transacoes };
}

function montarDebitoPagamentoFatura({ transacoesQuitadas, contaPagamentoId, dataBaixa, categorias, estorno }) {
  const doCartao = (transacoesQuitadas || []).filter((tx) => tx.origemTipo === "cartao");
  if (doCartao.length === 0 || !contaPagamentoId) return null;
  const total = doCartao.reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  // Estorno = desconto na fatura: reduz o valor debitado da conta (nunca acima do total da fatura)
  const valorEstorno = Math.min(Math.max(Math.round((Number(estorno?.valor) || 0) * 100) / 100, 0), total);
  let cats = [...categorias];
  let cat = cats.find((c) => c.tipo === "Despesa" && c.nome.trim().toUpperCase() === "PAGAMENTO DE FATURA");
  if (!cat) {
    cat = { id: uid(), nome: "Pagamento de Fatura", tipo: "Despesa", cor: "#6B7280", icone: "CreditCard", status: "ativo" };
    cats.push(cat);
  }
  const grupoId = uid();
  const tx = {
    id: uid(), tipo: "Despesa", descricao: "PAGAMENTO DE FATURA DE CARTÃO",
    valor: Math.round((total - valorEstorno) * 100) / 100, data: dataBaixa, origemTipo: "conta", origemId: contaPagamentoId,
    categoriaId: cat.id, subcategoriaId: null, dataInclusao: dataBaixa, dataRecebimento: null, status: "concluido",
    grupoPagamentoFatura: grupoId,
    ...(valorEstorno > 0 ? { valorFatura: total, estornoValor: valorEstorno, estornoDescricao: String(estorno?.descricao || "").trim() } : {})
  };
  return { tx, categorias: cats, idsQuitadosCartao: doCartao.map((x) => x.id), grupoId };
}

/* Estornos/créditos informados ao pagar fatura de cartão: o débito na conta já sai com o valor reduzido, mas as
   despesas do cartão continuam com o valor cheio nos resumos por mês. Este helper devolve o total estornado no
   mês (pela data do pagamento) para abater das despesas e o saldo do mês refletir o desconto. */
function estornosFaturaMes(transacoes, ano, mes) {
  return (transacoes || [])
    .filter((tx) => tx.status !== "cancelado" && tx.origemTipo === "conta" && tx.grupoPagamentoFatura && Number(tx.estornoValor) > 0 && tx.data)
    .filter((tx) => { const [y, m] = tx.data.split("-").map(Number); return y === ano && (m - 1) === mes; })
    .reduce((s, tx) => s + Number(tx.estornoValor), 0);
}

/* Ativos de investimento: saldo = último registro mensal informado; variação = frente ao registro anterior */
function registrosOrdenados(ativo) {
  return [...(ativo.registros || [])].sort((a, b) => a.data.localeCompare(b.data));
}
/* Saldo estimado numa data = último saldo registrado até ela + aportes − resgates lançados DEPOIS desse registro
   (até a data). Assim um aporte já aparece no patrimônio no dia em que é lançado, sem esperar a atualização
   de fim de mês; quando o saldo real for registrado, ele passa a ser a nova base e substitui a estimativa.
   Não afeta o cálculo de rendimento (detalheRendimentoAtivo), que compara só saldos registrados. */
function estimativaSaldoAtivo(ativo, dataLimite) {
  const regs = registrosOrdenados(ativo).filter((r) => r.data <= dataLimite);
  const ultimo = regs.length ? regs[regs.length - 1] : null;
  const desde = ultimo ? ultimo.data : "";
  const movsDepois = (ativo.movimentos || []).filter((m) => m.data && m.data > desde && m.data <= dataLimite);
  const fluxo = movsDepois.reduce((s, m) => s + (m.tipo === "aporte" ? (Number(m.valor) || 0) : -(Number(m.valor) || 0)), 0);
  return { saldo: (ultimo ? Number(ultimo.saldo) || 0 : 0) + fluxo, estimado: movsDepois.length > 0, dataRegistro: ultimo ? ultimo.data : null, fluxo };
}
function saldoAtivo(ativo) {
  return estimativaSaldoAtivo(ativo, hojeISO()).saldo;
}
/* Variação % real entre os dois últimos registros de saldo, descontando aportes/resgates feitos entre eles:
   ganho = saldo atual − saldo anterior − (aportes − resgates)
   %     = ganho ÷ (saldo anterior + aportes do período)
   Ex.: 146,80 → aporte 72,00 → 217,20: ganho = −1,60 → −1,60 ÷ 218,80 = −0,73% */
function variacaoAtivo(ativo) {
  const hojeStr = hojeISO();
  const regs = registrosOrdenados(ativo).filter((r) => r.data <= hojeStr);
  if (regs.length < 2) return null;
  const regAtual = regs[regs.length - 1], regAnt = regs[regs.length - 2];
  const atual = Number(regAtual.saldo) || 0;
  const anterior = Number(regAnt.saldo) || 0;
  const movs = (ativo.movimentos || []).filter((m) => m.data && m.data > regAnt.data && m.data <= regAtual.data);
  const aportes = movs.filter((m) => m.tipo === "aporte").reduce((s, m) => s + (Number(m.valor) || 0), 0);
  const resgates = movs.filter((m) => m.tipo !== "aporte").reduce((s, m) => s + (Number(m.valor) || 0), 0);
  const base = anterior + aportes;
  if (base <= 0) return null;
  return ((atual - anterior - aportes + resgates) / base) * 100;
}
function saldoAtivoNaData(ativo, dataLimite) {
  return estimativaSaldoAtivo(ativo, dataLimite).saldo;
}
function totalAportadoAtivo(ativo) {
  return (ativo.movimentos || []).filter((m) => m.tipo === "aporte").reduce((s, m) => s + (Number(m.valor) || 0), 0);
}
function totalResgatadoAtivo(ativo) {
  return (ativo.movimentos || []).filter((m) => m.tipo === "resgate").reduce((s, m) => s + (Number(m.valor) || 0), 0);
}
/* Valor líquido aportado (aportes - resgates) até uma data — usado como "base" do gráfico de evolução do patrimônio */
function valorAplicadoNaData(ativo, dataLimite) {
  return (ativo.movimentos || [])
    .filter((m) => m.data && m.data <= dataLimite)
    .reduce((s, m) => s + (m.tipo === "aporte" ? (Number(m.valor) || 0) : -(Number(m.valor) || 0)), 0);
}
/* Rendimento real de um ativo no período (fimAnterior, fimAtual]:
   ganho = saldo atualizado no fim − saldo atualizado anterior − (aportes − resgates feitos entre essas duas atualizações).
   Ex.: saldo 1,00 em 30/08, aporte de 2,00 em 05/09, saldo 3,50 em 30/09 → ganho = 3,50 − 1,00 − 2,00 = 0,50.
   Se o saldo do ativo não foi atualizado dentro do período, o rendimento dele no período é 0 (ainda sem informação),
   e os aportes feitos são considerados no mês em que o saldo for atualizado.
   O PRIMEIRO registro de saldo de um ativo é só o ponto de partida (não é ganho): se o ativo ainda não tinha
   saldo registrado antes do período, a base passa a ser o primeiro registro — e se o único registro do período
   é justamente o primeiro, o rendimento é 0. Sem isso, o saldo inteiro de um ativo recém-cadastrado contava
   como rendimento (a menos que todos os aportes anteriores estivessem lançados).
   Retorna o detalhamento { rendimento, saldoIni, saldoFim, fluxo, dataIni, dataFim } ou null quando não há
   informação no período. */
function detalheRendimentoAtivo(ativo, fimAnterior, fimAtual) {
  const regs = registrosOrdenados(ativo);
  const regsFim = regs.filter((r) => r.data <= fimAtual);
  if (!regsFim.length) return null;
  const regFim = regsFim[regsFim.length - 1];
  if (regFim.data <= fimAnterior) return null; // saldo não atualizado neste período
  const regsIni = regs.filter((r) => r.data <= fimAnterior);
  let regIni = regsIni.length ? regsIni[regsIni.length - 1] : null;
  if (!regIni) {
    regIni = regs[0]; // primeiro registro do ativo caiu dentro do período: vira a base
    if (regIni === regFim) return null; // único registro no período é o primeiro → só ponto de partida
  }
  const dataIni = regIni.data;
  const saldoIni = Number(regIni.saldo) || 0;
  const saldoFim = Number(regFim.saldo) || 0;
  const fluxo = (ativo.movimentos || [])
    .filter((m) => m.data && m.data > dataIni && m.data <= regFim.data)
    .reduce((s, m) => s + (m.tipo === "aporte" ? (Number(m.valor) || 0) : -(Number(m.valor) || 0)), 0);
  return { rendimento: saldoFim - saldoIni - fluxo, saldoIni, saldoFim, fluxo, dataIni, dataFim: regFim.data };
}
function rendimentoAtivoNoPeriodo(ativo, fimAnterior, fimAtual) {
  return detalheRendimentoAtivo(ativo, fimAnterior, fimAtual)?.rendimento || 0;
}
function ultimaAtualizacaoAtivo(ativo) {
  const datas = [
    ...(ativo.registros || []).map((r) => r.data),
    ...(ativo.movimentos || []).map((m) => m.data)
  ].filter(Boolean).sort();
  return datas.length ? datas[datas.length - 1] : null;
}

/* Classes de ativo com cotação automática disponível (via API pública) e onde ela vem de cada uma. */
const CLASSES_COM_TICKER_BRAPI = ["Ações", "FIIs"]; // B3 — via brapi.dev
const CLASSES_COM_ID_COINGECKO = ["Criptomoedas"]; // via CoinGecko

/* Sugestão de aporte por CLASSE: compara o valor atual de cada classe com a meta de alocação (%) e distribui
   o valor do aporte priorizando quem está mais "atrasado" — sem nunca sugerir mais do que o necessário pra
   cada classe chegar exatamente ao ideal. Se o aporte for maior do que o necessário pra zerar todo o atraso,
   o restante é distribuído seguindo a própria meta (todo mundo já balanceado, então segue proporção normal). */
function sugerirAportePorClasse(gruposClasse, metasClasse, aporte, totalAtualCarteira) {
  const totalFuturo = (Number(totalAtualCarteira) || 0) + aporte;
  const comMeta = TIPOS_ATIVO
    .map((classe) => ({ classe, valorAtual: gruposClasse.find((g) => g.classe === classe)?.valorTotal || 0, metaPct: Number(metasClasse?.[classe]) || 0 }))
    .filter((g) => g.metaPct > 0);
  if (comMeta.length === 0 || aporte <= 0) return [];

  const diffs = comMeta.map((g) => ({ ...g, diff: Math.max(0, (g.metaPct / 100) * totalFuturo - g.valorAtual) }));
  const somaDiffs = diffs.reduce((s, d) => s + d.diff, 0);

  let resultado;
  if (somaDiffs >= aporte) {
    // Não dá pra rebalancear tudo com esse aporte: prioriza proporcionalmente quem está mais atrasado.
    resultado = diffs.map((d) => ({ classe: d.classe, valorSugerido: somaDiffs > 0 ? (d.diff / somaDiffs) * aporte : 0 }));
  } else {
    // Dá pra zerar o atraso de todas as classes e ainda sobra: o resto segue a meta normalmente.
    const sobra = aporte - somaDiffs;
    const somaMetas = diffs.reduce((s, d) => s + d.metaPct, 0);
    resultado = diffs.map((d) => ({ classe: d.classe, valorSugerido: d.diff + (somaMetas > 0 ? (d.metaPct / somaMetas) * sobra : 0) }));
  }
  return resultado
    .filter((r) => r.valorSugerido > 0.01)
    .map((r) => {
      const g = comMeta.find((x) => x.classe === r.classe);
      const pctAtual = totalAtualCarteira > 0 ? (g.valorAtual / totalAtualCarteira) * 100 : 0;
      const pctFuturo = totalFuturo > 0 ? ((g.valorAtual + r.valorSugerido) / totalFuturo) * 100 : 0;
      return { classe: r.classe, valorSugerido: r.valorSugerido, valorAtual: g.valorAtual, pctAtual, pctIdeal: g.metaPct, pctFuturo };
    })
    .sort((a, b) => b.valorSugerido - a.valorSugerido);
}

/* Dentro de uma classe, distribui o valor sugerido entre os ativos já cadastrados: equilibra priorizando quem
   tem menos (meta igualitária dentro da classe) e dá uma leve preferência a quem caiu de preço hoje — "comprar
   na baixa" — quando há cotação do dia disponível para o ativo. Nunca zera ninguém por causa da variação do dia,
   é só um empurrão a mais em cima do balanceamento. */
function sugerirAporteAtivosDaClasse(ativosDaClasse, valorSugeridoClasse) {
  if (!ativosDaClasse.length || valorSugeridoClasse <= 0) return [];
  const valores = ativosDaClasse.map((a) => ({ ativo: a, valorAtual: saldoAtivo(a) }));
  const totalFuturoClasse = valores.reduce((s, v) => s + v.valorAtual, 0) + valorSugeridoClasse;
  const metaIgualitaria = totalFuturoClasse / valores.length;
  const diffs = valores.map((v) => ({ ...v, diff: Math.max(0, metaIgualitaria - v.valorAtual) }));
  const somaDiffs = diffs.reduce((s, d) => s + d.diff, 0);

  const pesos = diffs.map((d) => {
    const variacao = typeof d.ativo.variacaoDiaPct === "number" ? d.ativo.variacaoDiaPct : 0;
    const fatorTilt = Math.max(0.5, 1 - (variacao / 100) * 0.5); // caiu hoje → peso um pouco maior; subiu → um pouco menor
    const base = somaDiffs > 0 ? d.diff / somaDiffs : 1 / diffs.length;
    return { ativo: d.ativo, valorAtual: d.valorAtual, peso: base * fatorTilt };
  });
  const somaPesos = pesos.reduce((s, p) => s + p.peso, 0);
  return pesos
    .map((p) => ({ ativo: p.ativo, valorAtual: p.valorAtual, valorSugerido: somaPesos > 0 ? (p.peso / somaPesos) * valorSugeridoClasse : 0 }))
    .filter((r) => r.valorSugerido > 0.01)
    .sort((a, b) => b.valorSugerido - a.valorSugerido);
}

const MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
const MESES_LONGOS = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];

/* ============================================================
   SEED — estrutura inicial do "banco de dados"
   ============================================================ */
function seedDB() {
  const adminId = uid();
  return {
    usuarios: [
      {
        id: adminId, nome: "Usuário Demonstração", email: "",
        senha: null, foto: null, dataCadastro: nowISO(), ultimoAcesso: null, status: "ativo"
      }
    ],
    contas: [],
    cartoes: [],
    transacoes: [],
    categorias: [
      { id: uid(), nome: "Salário", tipo: "Receita", cor: "#2A78D6", icone: "Wallet", status: "ativo" },
      { id: uid(), nome: "Moradia", tipo: "Despesa", cor: "#EB6834", icone: "Home", status: "ativo" },
      { id: uid(), nome: "Alimentação", tipo: "Despesa", cor: "#B8862E", icone: "Utensils", status: "ativo" },
      { id: uid(), nome: "Transporte", tipo: "Despesa", cor: "#4A3AA7", icone: "Car", status: "ativo" }
    ].map((c) => ({ ...c, subcategoriasSeed: [] })),
    subcategorias: [],
    orcamentos: [],
    anotacoes: [],
    metas: [
      { id: uid(), nome: "Reserva de emergência", valorAlvo: 15000, dataAlvo: null, imagem: null, status: "ativo", movimentos: [] },
      { id: uid(), nome: "Viagem em família", valorAlvo: 6000, dataAlvo: null, imagem: null, status: "ativo", movimentos: [] }
    ],
    vencimentos: [],
    ativos: [],
    metaRendaMensal: 0,
    indices: INDICES_PADRAO,
    auditoria: [],
    tema: "light",
    sessao: null
  };
}

/* ============================================================
   STORAGE — leitura/gravação persistente
   ============================================================ */
const INDICES_PADRAO = {
  selic: { valor: 14.25, dataRef: "2026-06-17" },
  cdi: { valor: 14.15, dataRef: "2026-06-17" },
  ipca: { valor: 4.64, dataRef: "2026-07-10" },
  dolar: { valor: 5.11, dataRef: "2026-07-29" },
  bitcoin: { valor: 331413.24, dataRef: "2026-07-29" }
};
const DB_DEFAULTS = { usuarios: [], contas: [], cartoes: [], transacoes: [], categorias: [], subcategorias: [], metas: [], ativos: [], indices: INDICES_PADRAO, metaRendaMensal: 0, vencimentos: [], orcamentos: [], anotacoes: [], auditoria: [], veiculos: [], ordensServico: [], abastecimentos: [], listaCompras: [], tema: "light", permiteDeletarMovimentacoes: false, aparencia: { maiusculas: true, corFonte: "", corMenu: "", corFonteMenu: "" }, metasClasse: {}, brapiToken: "" };
function withDefaults(db) {
  const merged = { ...DB_DEFAULTS, ...db };
  Object.keys(DB_DEFAULTS).forEach((k) => { if (merged[k] === undefined || merged[k] === null) merged[k] = DB_DEFAULTS[k]; });
  // Repara registros salvos antes da correção do bug de id ausente (contas/categorias/subcategorias/cartões criados pela UI)
  ["contas", "cartoes", "categorias", "subcategorias"].forEach((chave) => {
    merged[chave] = (merged[chave] || []).map((item) => (item && item.id) ? item : { ...item, id: uid() });
  });
  // Migra metas do modelo antigo (valorAtual fixo) para o novo (histórico de movimentos)
  merged.metas = (merged.metas || []).map((m) => {
    if (!m.movimentos) {
      const movimentos = m.valorAtual > 0 ? [{ id: uid(), tipo: "aporte", valor: m.valorAtual, data: hojeISO(), criadoEm: nowISO() }] : [];
      return { dataAlvo: null, imagem: null, status: "ativo", ...m, movimentos };
    }
    return m;
  });
  // Corrige categorias que ficaram cinzas por terem sido criadas automaticamente na importação (bug já corrigido)
  let indiceCor = 0;
  merged.categorias = (merged.categorias || []).map((c) => {
    if (c.cor === "#6B7280" && c.nome?.trim().toUpperCase() !== "TRANSFERÊNCIA ENTRE CONTAS") {
      const cor = CORES[indiceCor % CORES.length];
      indiceCor++;
      return { ...c, cor };
    }
    return c;
  });
  return merged;
}

/* ============================================================
   SUPABASE — configuração e persistência na nuvem
   ============================================================
   As chaves abaixo vêm de variáveis de ambiente do Vite (arquivo .env local,
   ou variáveis de ambiente configuradas no Netlify em produção). Veja o
   DEPLOY.md para o passo a passo completo — Supabase → GitHub → Netlify.
*/
const SUPABASE_URL = import.meta.env.VITE_SUPABASE_URL || "";
const SUPABASE_ANON_KEY = import.meta.env.VITE_SUPABASE_ANON_KEY || "";
const SUPABASE_CONFIGURADO = !!SUPABASE_URL && !!SUPABASE_ANON_KEY;
const supabase = SUPABASE_CONFIGURADO ? createClient(SUPABASE_URL, SUPABASE_ANON_KEY) : null;

const TABELA_DADOS = "financas_dados";
const TABELA_PUSH = "push_subscriptions";

/* ============================================================
   NOTIFICAÇÕES PUSH — lembretes de vencimento fora do app
   Chave pública VAPID (pode ficar exposta no código, é feita pra isso — a privada
   fica só no servidor/Netlify, nunca aqui). Sem ela configurada, a seção de
   notificações em Configurações mostra "indisponível" em vez de quebrar.
   ============================================================ */
const VAPID_PUBLIC_KEY = import.meta.env.VITE_VAPID_PUBLIC_KEY || "";

function urlBase64ParaUint8Array(base64String) {
  const padding = "=".repeat((4 - (base64String.length % 4)) % 4);
  const base64 = (base64String + padding).replace(/-/g, "+").replace(/_/g, "/");
  const rawData = atob(base64);
  return Uint8Array.from([...rawData].map((c) => c.charCodeAt(0)));
}

/* Busca a inscrição de push já ativa neste navegador (se houver) — usada tanto pra
   mostrar o estado correto do botão em Configurações quanto na hora de desativar. */
async function inscricaoPushAtual() {
  if (!("serviceWorker" in navigator) || !("PushManager" in window)) return null;
  const registro = await navigator.serviceWorker.ready;
  return registro.pushManager.getSubscription();
}

async function ativarNotificacoesPush(userId) {
  if (!VAPID_PUBLIC_KEY) throw new Error("Notificações não configuradas neste app ainda (falta VITE_VAPID_PUBLIC_KEY).");
  if (!("serviceWorker" in navigator) || !("PushManager" in window)) throw new Error("Este navegador não suporta notificações push.");
  const permissao = await Notification.requestPermission();
  if (permissao !== "granted") throw new Error("Permissão de notificação negada.");
  const registro = await navigator.serviceWorker.ready;
  let inscricao = await registro.pushManager.getSubscription();
  if (!inscricao) {
    inscricao = await registro.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: urlBase64ParaUint8Array(VAPID_PUBLIC_KEY) });
  }
  const json = inscricao.toJSON();
  const { error } = await supabase.from(TABELA_PUSH).upsert({
    user_id: userId, endpoint: json.endpoint, p256dh: json.keys.p256dh, auth: json.keys.auth
  }, { onConflict: "endpoint" });
  if (error) throw error;
  return inscricao;
}

async function desativarNotificacoesPush() {
  const inscricao = await inscricaoPushAtual();
  if (!inscricao) return;
  const endpoint = inscricao.endpoint;
  await inscricao.unsubscribe().catch(() => {});
  if (supabase) await supabase.from(TABELA_PUSH).delete().eq("endpoint", endpoint);
}

/* Busca os dados desta pessoa na nuvem. Se for o primeiro acesso (linha ainda não existe),
   cria a semente inicial (seedDB) já vinculada a este usuário e ao e-mail confirmado pelo Supabase Auth. */
async function carregarDadosNuvem(usuarioAuth) {
  const { data, error } = await supabase
    .from(TABELA_DADOS)
    .select("dados, atualizado_em")
    .eq("user_id", usuarioAuth.id)
    .maybeSingle();
  if (error) throw error;
  if (data?.dados) return { dados: withDefaults(data.dados), atualizadoEm: data.atualizado_em };

  const seeded = seedDB();
  seeded.categorias = seeded.categorias.map(({ subcategoriasSeed, ...c }) => c);
  seeded.usuarios = [{
    id: usuarioAuth.id, nome: usuarioAuth.user_metadata?.nome || usuarioAuth.email.split("@")[0],
    email: usuarioAuth.email, senha: null, foto: null, dataCadastro: nowISO(), ultimoAcesso: nowISO(), status: "ativo"
  }];
  const agora = nowISO();
  const { error: erroInsert } = await supabase.from(TABELA_DADOS).insert({ user_id: usuarioAuth.id, dados: seeded, atualizado_em: agora });
  if (erroInsert) throw erroInsert;
  return { dados: seeded, atualizadoEm: agora };
}

/* Salva no Supabase, mas só efetiva a gravação se ninguém mais tiver salvo depois da última vez que
   ESTE navegador leu os dados (comparando com atualizadoEmEsperado). Isso é o que impede uma aba/aparelho
   com dados desatualizados de apagar silenciosamente o que foi feito em outro lugar nesse meio-tempo.
   Retorna { ok, conflito, atualizadoEm } — "conflito" significa que outra sessão salvou primeiro e nada
   foi sobrescrito aqui; quem chamou deve avisar a pessoa e recarregar os dados antes de tentar de novo. */
async function salvarDadosNuvem(userId, dados, atualizadoEmEsperado) {
  // Não mandamos atualizado_em aqui: o gatilho do banco (financas_dados_atualizado_em, no schema.sql) já
  // define esse valor sozinho a cada UPDATE, usando o relógio do próprio Postgres. Se calculássemos esse
  // horário aqui no navegador e confiássemos nele, ele nunca bateria exatamente com o que o gatilho grava —
  // e a próxima comparação abaixo sempre acusaria "conflito" por engano, mesmo sem nenhuma outra aba/aparelho.
  let query = supabase.from(TABELA_DADOS).update({ dados }).eq("user_id", userId);
  if (atualizadoEmEsperado) query = query.eq("atualizado_em", atualizadoEmEsperado);
  const { data, error } = await query.select("atualizado_em");
  if (error) {
    console.error("Falha ao sincronizar com a nuvem:", error);
    return { ok: false, conflito: false, atualizadoEm: atualizadoEmEsperado };
  }
  if (!data || data.length === 0) {
    return { ok: false, conflito: true, atualizadoEm: atualizadoEmEsperado };
  }
  // Usa o valor que realmente ficou gravado (devolvido pelo próprio Postgres), não um cálculo local.
  return { ok: true, conflito: false, atualizadoEm: data[0].atualizado_em };
}

/* ============================================================
   APP
   ============================================================ */

const ROUTE_TITLES = {
  dashboard: "Painel Geral",
  contas: "Contas",
  cartoes: "Cartões",
  transacoes: "Transações",
  planejamento: "Planejamento",
  compras: "Lista de Compras",
  metas: "Metas",
  investimentos: "Investimentos",
  relatorios: "Relatórios",
  analista: "Analista Financeiro",
  categorias: "Categorias & Subcategorias",
  veiculos: "Veículos",
  auditoria: "Auditoria",
  config: "Configurações"
};

/* ============================================================
   LOGIN
   ============================================================ */
function LoginScreen({ t, theme, toggleTheme, db, onLogin, onCriarConta, onRecuperarSenha }) {
  const [email, setEmail] = useState("");
  const [senha, setSenha] = useState("");
  const [showPass, setShowPass] = useState(false);
  const [manter, setManter] = useState(true);
  const [erro, setErro] = useState("");
  const [enviando, setEnviando] = useState(false);
  const [recuperar, setRecuperar] = useState(false);
  const [recEnviado, setRecEnviado] = useState(false);
  const [modoCriarConta, setModoCriarConta] = useState(false);

  const submit = async (e) => {
    e.preventDefault();
    setErro("");
    if (!email.trim() || !senha.trim()) {
      setErro("Preencha e-mail e senha para continuar.");
      return;
    }
    setEnviando(true);
    try {
      const res = modoCriarConta ? await onCriarConta(email.trim(), senha.trim()) : await onLogin(email.trim(), senha.trim());
      if (res) setErro(res);
    } catch (err) {
      console.error("Erro ao entrar:", err);
      setErro("Não foi possível entrar agora. Tente novamente.");
    } finally {
      setEnviando(false);
    }
  };

  const enviarRecuperacao = async () => {
    setErro("");
    setEnviando(true);
    try {
      const res = await onRecuperarSenha(email.trim());
      if (res) setErro(res); else setRecEnviado(true);
    } catch (err) {
      setErro("Não foi possível enviar agora. Tente novamente.");
    } finally {
      setEnviando(false);
    }
  };

  return (
    <div style={{ minHeight: 620, display: "flex", background: t.bg, fontFamily: FONT_STACK, color: t.text }}>
      <style>{`.display{font-weight:700;} .mono{font-family:ui-monospace,'SF Mono','Cascadia Code',Consolas,monospace;}`}</style>

      {/* Coluna de marca */}
      <div style={{ width: 220, flexShrink: 0, background: t.sidebarBg, color: t.sidebarText, padding: "28px 20px" }} className="sidebar-desktop">
        <div style={{ display: "flex", alignItems: "center", gap: 9 }}>
          <div style={{ width: 26, height: 26, borderRadius: 7, background: t.primary, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
            <Landmark size={14} color={t.primaryText} />
          </div>
          <span className="display" style={{ fontSize: 15, fontWeight: 700, letterSpacing: 0.2 }}>Orçamento Familiar</span>
        </div>
      </div>

      {/* Formulário */}
      <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", padding: 24, position: "relative" }}>
        <button onClick={toggleTheme} title="Alternar tema" style={{ position: "absolute", top: 20, right: 20, width: 38, height: 38, borderRadius: 10, border: `1px solid ${t.border}`, background: t.surface, color: t.text, display: "flex", alignItems: "center", justifyContent: "center" }}>
          {theme === "light" ? <Moon size={16} /> : <Sun size={16} />}
        </button>

        <div style={{ width: "100%", maxWidth: 380 }}>
          {!recuperar ? (
            <>
              <h1 className="display" style={{ fontSize: 24, fontWeight: 700, marginBottom: 4 }}>{modoCriarConta ? "Criar conta" : "Entrar"}</h1>
              <p style={{ color: t.textMuted, fontSize: 13.5, marginBottom: 26 }}>{modoCriarConta ? "Crie seu acesso para sincronizar em qualquer dispositivo." : "Acesse a gestão financeira da sua família."}</p>

              <form onSubmit={submit}>
                <Field label="E-mail" icon={<Mail size={15} />} t={t}>
                  <input type="text" value={email} onChange={(e) => setEmail(e.target.value)}
                    placeholder="voce@email.com"
                    style={inputStyle(t)} />
                </Field>
                <Field label="Senha" icon={<Lock size={15} />} t={t} rightIcon={
                  <button type="button" onClick={() => setShowPass((s) => !s)} style={{ background: "none", border: "none", color: t.textMuted, display: "flex" }}>
                    {showPass ? <EyeOff size={15} /> : <Eye size={15} />}
                  </button>
                }>
                  <input type={showPass ? "text" : "password"} value={senha} onChange={(e) => setSenha(e.target.value)}
                    placeholder={modoCriarConta ? "Crie uma senha (mín. 6 caracteres)" : "Senha"}
                    style={inputStyle(t)} />
                </Field>

                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", margin: "14px 0 20px" }}>
                  {!modoCriarConta ? (
                    <>
                      <label style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 13, color: t.textMuted, cursor: "pointer" }}>
                        <input type="checkbox" checked={manter} onChange={(e) => setManter(e.target.checked)} />
                        Manter conectado
                      </label>
                      <button type="button" onClick={() => setRecuperar(true)} style={{ background: "none", border: "none", color: t.primary, fontSize: 13, fontWeight: 600 }}>
                        Esqueci minha senha
                      </button>
                    </>
                  ) : <span />}
                </div>

                {erro && <div style={{ background: `${t.danger}18`, color: t.danger, fontSize: 13, padding: "9px 12px", borderRadius: 8, marginBottom: 16 }}>{erro}</div>}

                <button type="submit" onClick={submit} disabled={enviando} style={{ width: "100%", padding: "12px 16px", borderRadius: 10, border: "none", background: t.primary, color: t.primaryText, fontWeight: 600, fontSize: 14.5, display: "flex", alignItems: "center", justifyContent: "center", gap: 8, opacity: enviando ? 0.7 : 1 }}>
                  {enviando ? (modoCriarConta ? "Criando…" : "Entrando…") : <>{modoCriarConta ? "Criar conta" : "Entrar"} <ArrowRight size={16} /></>}
                </button>
              </form>

              <button type="button" onClick={() => { setModoCriarConta((s) => !s); setErro(""); }} style={{ width: "100%", marginTop: 16, background: "none", border: "none", color: t.textMuted, fontSize: 13, textAlign: "center" }}>
                {modoCriarConta ? "Já tem conta? " : "Ainda não tem conta? "}
                <span style={{ color: t.primary, fontWeight: 600 }}>{modoCriarConta ? "Entrar" : "Criar conta"}</span>
              </button>
            </>
          ) : (
            <>
              <h1 className="display" style={{ fontSize: 24, fontWeight: 700, marginBottom: 4 }}>Recuperar senha</h1>
              <p style={{ color: t.textMuted, fontSize: 13.5, marginBottom: 26 }}>Informe seu e-mail cadastrado para receber as instruções.</p>
              {!recEnviado ? (
                <div>
                  <Field label="E-mail" icon={<Mail size={15} />} t={t}>
                    <input type="email" value={email} onChange={(e) => setEmail(e.target.value)} style={inputStyle(t)} />
                  </Field>
                  {erro && <div style={{ background: `${t.danger}18`, color: t.danger, fontSize: 13, padding: "9px 12px", borderRadius: 8, marginTop: 4 }}>{erro}</div>}
                  <button onClick={enviarRecuperacao} disabled={enviando} style={{ width: "100%", marginTop: 16, padding: "12px 16px", borderRadius: 10, border: "none", background: t.primary, color: t.primaryText, fontWeight: 600, fontSize: 14.5, opacity: enviando ? 0.7 : 1 }}>
                    {enviando ? "Enviando…" : "Enviar instruções"}
                  </button>
                </div>
              ) : (
                <div style={{ background: `${t.primary}18`, color: t.primary, padding: "12px 14px", borderRadius: 10, fontSize: 13.5 }}>
                  Se o e-mail existir em nossa base, as instruções de recuperação foram enviadas.
                </div>
              )}
              <button onClick={() => { setRecuperar(false); setRecEnviado(false); setErro(""); }} style={{ marginTop: 18, background: "none", border: "none", color: t.textMuted, fontSize: 13 }}>
                ← Voltar ao login
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

function Field({ label, icon, rightIcon, t, children }) {
  return (
    <label style={{ display: "block", marginBottom: 13, minWidth: 0 }}>
      <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 6 }}>{label}</div>
      <div style={{ display: "flex", alignItems: "center", gap: 8, border: `1px solid ${t.border}`, borderRadius: 10, padding: "0 12px", background: t.surface, minWidth: 0 }}>
        <span style={{ color: t.textMuted, display: "flex", flexShrink: 0 }}>{icon}</span>
        {children}
        {rightIcon}
      </div>
    </label>
  );
}

/* Ordena por nome em ordem alfabética (pt-BR), sem alterar o array original */
function ordenarPorNome(arr, chave = "nome") {
  return [...(arr || [])].sort((a, b) => String(a[chave] || "").localeCompare(String(b[chave] || ""), "pt-BR", { sensitivity: "base" }));
}

/* Campo de texto com sugestões em menu suspenso (estilo igual ao select de categoria/subcategoria), sempre em ordem
   alfabética e atualizado automaticamente conforme novos valores vão sendo cadastrados. */
function InputComSugestoes({ t, value, onChange, sugestoes, placeholder }) {
  const [aberto, setAberto] = useState(false);
  const ref = useRef(null);

  useEffect(() => {
    const aoClicarFora = (e) => { if (ref.current && !ref.current.contains(e.target)) setAberto(false); };
    document.addEventListener("mousedown", aoClicarFora);
    return () => document.removeEventListener("mousedown", aoClicarFora);
  }, []);

  const listaOrdenada = Array.from(new Set((sugestoes || []).filter(Boolean))).sort((a, b) => a.localeCompare(b, "pt-BR", { sensitivity: "base" }));
  const filtradas = value ? listaOrdenada.filter((s) => s.toUpperCase().includes(value.toUpperCase())) : listaOrdenada;

  return (
    <div ref={ref} style={{ position: "relative", flex: 1, minWidth: 0 }}>
      <input
        value={value}
        onChange={(e) => { onChange(aplicaCaixa(e.target.value)); setAberto(true); }}
        onFocus={() => setAberto(true)}
        style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }}
        placeholder={placeholder}
        autoComplete="off"
      />
      {aberto && filtradas.length > 0 && (
        <div style={{ position: "absolute", top: "calc(100% + 4px)", left: 0, right: 0, background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, boxShadow: t.shadow, zIndex: 30, maxHeight: 180, overflowY: "auto" }}>
          {filtradas.map((s) => (
            <button key={s} type="button" onMouseDown={(e) => e.preventDefault()} onClick={() => { onChange(s); setAberto(false); }}
              style={{ display: "block", width: "100%", textAlign: "left", padding: "8px 12px", background: "none", border: "none", borderBottom: `1px solid ${t.border}`, fontSize: 12.5, color: t.text, cursor: "pointer" }}>
              {s}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}
const inputStyle = (t) => ({ flex: 1, minWidth: 0, border: "none", outline: "none", padding: "11px 0", background: "transparent", color: t.text, fontSize: 14 });
const selectStyle = (t) => ({ flex: 1, minWidth: 0, border: "none", outline: "none", padding: "11px 0", background: t.surface, color: t.text, fontSize: 14, appearance: "auto", colorScheme: t.mode === "dark" ? "dark" : "light" });

/* ============================================================
   SIDEBAR
   ============================================================ */
const NAV = [
  { id: "dashboard", label: "Painel Geral", icon: LayoutDashboard, disabled: false },
  { id: "contas", label: "Contas", icon: Wallet, disabled: false },
  { id: "cartoes", label: "Cartões", icon: CreditCard, disabled: false },
  { id: "categorias", label: "Categorias", icon: Tags, disabled: false },
  { id: "veiculos", label: "Veículos", icon: Car, disabled: false },
  { id: "auditoria", label: "Auditoria", icon: HistoryIcon, disabled: false },
  { divider: true },
  { id: "transacoes", label: "Transações", icon: Receipt, disabled: false },
  { id: "planejamento", label: "Planejamento", icon: SlidersHorizontal, disabled: false },
  { id: "compras", label: "Lista de Compras", icon: ShoppingCart, disabled: false },
  { id: "metas", label: "Metas", icon: Target, disabled: false },
  { id: "investimentos", label: "Investimentos", icon: TrendingUp, disabled: false },
  { id: "relatorios", label: "Relatórios", icon: BarChart3, disabled: false },
  { id: "analista", label: "Analista Financeiro", icon: LineChartIcon, disabled: false },
  { divider: true },
  { id: "config", label: "Configurações", icon: Settings, disabled: false }
];

function Sidebar({ t, route, setRoute, sidebarOpen, setSidebarOpen, mobileOpen, setMobileOpen, session }) {
  const width = sidebarOpen ? 236 : 72;
  const content = (
    <div style={{ width, transition: "width .18s", background: t.sidebarBg, color: t.sidebarText, height: "100%", display: "flex", flexDirection: "column", padding: "18px 12px", overflow: "hidden" }}>
      <style>{`.nav-item{padding:10px 11px}
        @media (max-height:760px){.nav-head{padding-bottom:14px!important}.nav-item{padding:8px 11px}.nav-div{margin:6px 6px!important}.nav-list{gap:2px!important}}
        @media (max-height:690px){.nav-head{padding-bottom:10px!important}.nav-item{padding:6px 11px}.nav-div{margin:4px 6px!important}.nav-list{gap:1px!important}}
        @media (max-height:620px){.nav-item{padding:4px 11px;font-size:13px!important}.nav-div{margin:3px 6px!important}}
        @media (max-height:560px){.nav-item{padding:2px 11px}.nav-head{padding-bottom:6px!important}}`}</style>
      <div className="nav-head" style={{ display: "flex", alignItems: "center", gap: 10, padding: "0 6px 20px", justifyContent: sidebarOpen ? "flex-start" : "center" }}>
        <div style={{ width: 30, height: 30, minWidth: 30, borderRadius: 8, background: t.primary, display: "flex", alignItems: "center", justifyContent: "center" }}>
          <Landmark size={16} color={t.primaryText} />
        </div>
        {sidebarOpen && <span className="display" style={{ fontWeight: 700, fontSize: 15.5, whiteSpace: "nowrap" }}>Orçamento Familiar</span>}
      </div>

      <nav className="scrollbar nav-list" style={{ display: "flex", flexDirection: "column", gap: 3, overflowY: "auto", minHeight: 0 }}>
        {NAV.map((item, i) =>
          item.divider ? (
            <div key={i} className="nav-div" style={{ height: 1, background: t.sidebarLine, margin: "8px 6px" }} />
          ) : (
            <button
              key={item.id}
              className="nav-item"
              disabled={item.disabled}
              onClick={() => { setRoute(item.id); setMobileOpen(false); }}
              title={item.disabled ? `${item.label} — módulo futuro` : item.label}
              style={{
                display: "flex", alignItems: "center", gap: 11, borderRadius: 9,
                border: "none", background: route === item.id ? t.sidebarActiveBg : "transparent",
                color: item.disabled ? t.sidebarMuted : (route === item.id ? t.sidebarActiveText : t.sidebarText),
                fontSize: 13.5, fontWeight: 500, textAlign: "left", opacity: item.disabled ? 0.55 : 1,
                cursor: item.disabled ? "default" : "pointer", justifyContent: sidebarOpen ? "flex-start" : "center"
              }}>
              <item.icon size={17} style={{ minWidth: 17 }} />
              {sidebarOpen && <span style={{ whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{item.label}</span>}
              {sidebarOpen && item.disabled && <span style={{ marginLeft: "auto", fontSize: 9.5, background: t.sidebarActiveBg, padding: "2px 6px", borderRadius: 6, whiteSpace: "nowrap" }}>EM BREVE</span>}
            </button>
          )
        )}
      </nav>

      <button onClick={() => setSidebarOpen((s) => !s)} className="sidebar-desktop"
        style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 6, padding: "9px", borderRadius: 9, border: `1px solid ${t.sidebarLine}`, background: "transparent", color: t.sidebarMuted, fontSize: 12, marginTop: 10, flexShrink: 0 }}>
        {sidebarOpen ? <><ChevronLeft size={15} /> Recolher</> : <ChevronRight size={15} />}
      </button>
    </div>
  );

  return (
    <>
      <div className="sidebar-desktop" style={{ height: "auto" }}>{content}</div>
      {mobileOpen && (
        <div className="sidebar-mobile-overlay" style={{ position: "fixed", inset: 0, zIndex: 50, display: "flex" }}>
          <div onClick={() => setMobileOpen(false)} style={{ position: "absolute", inset: 0, background: "rgba(0,0,0,0.45)" }} />
          <div style={{ position: "relative", zIndex: 1 }}>{content}</div>
        </div>
      )}
    </>
  );
}

/* ============================================================
   HEADER
   ============================================================ */
function Header({ t, theme, toggleTheme, session, onLogout, onMenu, routeTitle }) {
  const [menuOpen, setMenuOpen] = useState(false);
  return (
    <header style={{ height: 62, borderBottom: `1px solid ${t.border}`, display: "flex", alignItems: "center", justifyContent: "space-between", padding: "0 20px", background: t.surface, position: "sticky", top: 0, zIndex: 10 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
        <button className="sidebar-mobile-overlay" onClick={onMenu} style={{ background: "none", border: "none", color: t.text, display: "flex" }}>
          <Menu size={20} />
        </button>
        <h1 className="display" style={{ fontSize: 16.5, fontWeight: 600 }}>{routeTitle}</h1>
      </div>
      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
        <button onClick={toggleTheme} title="Alternar tema" style={{ width: 36, height: 36, borderRadius: 9, border: `1px solid ${t.border}`, background: t.surfaceAlt, color: t.text, display: "flex", alignItems: "center", justifyContent: "center" }}>
          {theme === "light" ? <Moon size={15} /> : <Sun size={15} />}
        </button>
        <div style={{ position: "relative" }}>
          <button onClick={() => setMenuOpen((s) => !s)} style={{ display: "flex", alignItems: "center", gap: 8, border: `1px solid ${t.border}`, background: t.surfaceAlt, borderRadius: 9, padding: "5px 10px 5px 5px" }}>
            <div style={{ width: 26, height: 26, borderRadius: "50%", background: t.primary, color: t.primaryText, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, fontWeight: 700 }}>
              {session.nome.split(" ").map((n) => n[0]).slice(0, 2).join("").toUpperCase()}
            </div>
            <span style={{ fontSize: 13, fontWeight: 500, color: t.text }}>{session.nome.split(" ")[0]}</span>
          </button>
          {menuOpen && (
            <div style={{ position: "absolute", right: 0, top: 44, background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, boxShadow: t.shadow, width: 220, padding: 8, zIndex: 20 }}>
              <div style={{ padding: "8px 10px", borderBottom: `1px solid ${t.border}`, marginBottom: 6 }}>
                <div style={{ fontSize: 13, fontWeight: 600 }}>{session.nome}</div>
                <div style={{ fontSize: 11.5, color: t.textMuted }}>{session.email}</div>
              </div>
              <button onClick={onLogout} style={{ display: "flex", alignItems: "center", gap: 8, width: "100%", padding: "8px 10px", background: "none", border: "none", color: t.danger, fontSize: 13, borderRadius: 7 }}>
                <LogOut size={14} /> Sair
              </button>
            </div>
          )}
        </div>
      </div>
    </header>
  );
}

/* ============================================================
   DASHBOARD
   ============================================================ */
/* Banner do Dashboard: manutenções de veículo próximas (faltando ≤ antecedência) ou vencidas */
/* Despesas fixas que terminam neste mês, no próximo, ou terminaram no mês passado (e ainda não foram renovadas/dispensadas) */
function fixasQueTerminam(db, hojeIso = hojeISO()) {
  const grupos = new Map();
  (db.transacoes || []).forEach((tx) => {
    if (!tx.fixa || !tx.grupoParcelamento || tx.status === "cancelado" || tx.metaId || !tx.data) return;
    if (!grupos.has(tx.grupoParcelamento)) grupos.set(tx.grupoParcelamento, []);
    grupos.get(tx.grupoParcelamento).push(tx);
  });
  const dispensadas = new Set(db.fixasDispensadas || []);
  const mesHoje = hojeIso.slice(0, 7);
  const mesAnterior = addMonthsISO(`${mesHoje}-01`, -1).slice(0, 7);
  const mesProximo = addMonthsISO(`${mesHoje}-01`, 1).slice(0, 7);
  const lista = [];
  grupos.forEach((arr, grupoId) => {
    if (dispensadas.has(grupoId)) return;
    const ord = [...arr].sort((a, b) => a.data.localeCompare(b.data));
    const ultima = ord[ord.length - 1];
    const mesFim = ultima.data.slice(0, 7);
    if (mesFim < mesAnterior || mesFim > mesProximo) return;
    lista.push({ grupoId, descricao: baseDescricaoTx(ultima.descricao), valor: Number(ultima.valor) || 0, ultimaData: ultima.data, mesFim, qtd: ord.length, encerrada: mesFim < mesHoje, modelo: ultima });
  });
  return lista.sort((a, b) => a.ultimaData.localeCompare(b.ultimaData));
}
/* Acrescenta mais N meses a uma despesa fixa (continua a numeração e atualiza o "(n/total)" das anteriores) */
function renovarDespesaFixa(db, grupoId, meses, valorNovo) {
  const doGrupo = (db.transacoes || []).filter((tx) => tx.grupoParcelamento === grupoId && tx.fixa);
  const validas = doGrupo.filter((tx) => tx.status !== "cancelado" && tx.data).sort((a, b) => a.data.localeCompare(b.data));
  if (!validas.length) return db;
  const ultima = validas[validas.length - 1];
  const base = baseDescricaoTx(ultima.descricao);
  const totalAtual = Math.max(Number(ultima.ocorrenciaTotal) || 0, Number(ultima.ocorrenciaAtual) || 0, validas.length);
  const novoTotal = totalAtual + meses;
  const novas = Array.from({ length: meses }, (_, i) => ({
    id: uid(), tipo: "Despesa", descricao: `${base} (${totalAtual + i + 1}/${novoTotal})`,
    valor: Number(valorNovo) || Number(ultima.valor), data: addMonthsISO(ultima.data, i + 1),
    origemTipo: ultima.origemTipo, origemId: ultima.origemId, categoriaId: ultima.categoriaId, subcategoriaId: ultima.subcategoriaId || null,
    recorrencia: "Mensal", ocorrenciaAtual: totalAtual + i + 1, ocorrenciaTotal: novoTotal, fixa: true, grupoParcelamento: grupoId,
    dataInclusao: null, dataRecebimento: null, status: "pendente", dataBaixa: null, contaPagamentoId: null
  }));
  const atualizadas = (db.transacoes || []).map((tx) => {
    if (tx.grupoParcelamento !== grupoId || !tx.fixa) return tx;
    return { ...tx, ocorrenciaTotal: novoTotal, descricao: String(tx.descricao || "").replace(/\(\d+\/\d+\)\s*$/, (m0) => `(${(m0.match(/\((\d+)/) || [])[1]}/${novoTotal})`) };
  });
  return { ...db, transacoes: [...atualizadas, ...novas] };
}
function BannerDespesasFixas({ t, db, onChange }) {
  const [renovando, setRenovando] = useState(null);
  const [meses, setMeses] = useState(12);
  const [centavos, setCentavos] = useState(0);
  const lista = fixasQueTerminam(db);
  if (!lista.length || !onChange) return null;
  const abrir = (f) => { setRenovando(f); setMeses(12); setCentavos(Math.round(f.valor * 100)); };
  const confirmar = () => {
    const f = renovando;
    onChange(renovarDespesaFixa(db, f.grupoId, meses, centavos / 100), { tipoOperacao: "criação", entidade: "Transação", entidadeId: f.grupoId, detalhe: `${f.descricao} — despesa fixa renovada por mais ${meses} meses (${fmtBRL(centavos / 100)}/mês)` });
    setRenovando(null);
  };
  const dispensar = (f) => onChange({ ...db, fixasDispensadas: [...(db.fixasDispensadas || []), f.grupoId] }, { tipoOperacao: "edição", entidade: "Transação", entidadeId: f.grupoId, detalhe: `${f.descricao} — despesa fixa encerrada (não renovar)` });
  const cor = lista.some((f) => f.encerrada) ? t.danger : t.accent;
  const rotuloMes = (iso) => `${MESES_LONGOS[Number(iso.slice(5, 7)) - 1]}/${iso.slice(2, 4)}`;
  return (
    <div data-card="fixas" style={{ background: `${cor}0D`, border: `1.5px solid ${cor}50`, borderRadius: 14, padding: "14px 16px", marginBottom: 18 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
        <Repeat size={16} color={cor} />
        <span style={{ fontSize: 13, fontWeight: 700 }}>Despesas fixas terminando</span>
        <span style={{ fontSize: 11, fontWeight: 700, color: cor, textTransform: "uppercase", letterSpacing: 0.3, marginLeft: "auto" }}>{lista.length} {lista.length === 1 ? "despesa" : "despesas"}</span>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(280px, 1fr))", gap: 8 }}>
        {lista.map((f) => (
          <div key={f.grupoId} style={{ background: t.surface, border: `1px solid ${cor}50`, borderRadius: 10, padding: "10px 12px" }}>
            <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 2 }}>{f.descricao}</div>
            <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 8 }}>
              <span className="mono" style={{ color: t.text, fontWeight: 600 }}>{fmtBRL(f.valor)}</span>/mês · {f.encerrada ? "terminou em" : "última em"} <strong style={{ color: cor }}>{rotuloMes(f.ultimaData)}</strong> ({dataBR(f.ultimaData)}) · {f.qtd} lançamentos
            </div>
            <div style={{ display: "flex", gap: 6 }}>
              <button onClick={() => abrir(f)} style={{ ...btnPrimary(t), padding: "6px 12px", fontSize: 12 }}><Repeat size={12} /> Renovar</button>
              <button onClick={() => dispensar(f)} style={{ ...btnGhost(t), padding: "6px 12px", fontSize: 12 }} title="Não vai mais avisar sobre esta despesa">Não renovar</button>
            </div>
          </div>
        ))}
      </div>
      {renovando && (
        <ModalShell t={t} title="Renovar despesa fixa" onClose={() => setRenovando(null)} maxWidth={400}>
          <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 4 }}>{renovando.descricao}</div>
          <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 12 }}>Hoje termina em {dataBR(renovando.ultimaData)}. Os novos lançamentos entram como pendentes, mês a mês.</div>
          <Field label="Valor mensal (pode reajustar)" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
            <CurrencyInput t={t} centavos={centavos} onChange={setCentavos} />
          </Field>
          <Field label="Renovar por" t={t} icon={<Repeat size={14} />}>
            <select value={meses} onChange={(e) => setMeses(Number(e.target.value))} style={selectStyle(t)}>
              {[3, 6, 12, 18, 24, 36].map((m) => <option key={m} value={m}>{m} meses</option>)}
            </select>
          </Field>
          <p style={{ fontSize: 11.5, color: t.textMuted, margin: "-4px 0 14px" }}>
            Novos lançamentos de {rotuloMes(addMonthsISO(renovando.ultimaData, 1))} até {rotuloMes(addMonthsISO(renovando.ultimaData, meses))} · total {fmtBRL((centavos / 100) * meses)}
          </p>
          <button disabled={centavos <= 0} onClick={confirmar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: centavos > 0 ? 1 : 0.5 }}><Check size={15} /> Renovar</button>
        </ModalShell>
      )}
    </div>
  );
}

function BannerLembretesVeiculos({ t, db, onVerVeiculo }) {
  const pendentes = lembretesPendentes(db);
  if (!pendentes.length) return null;
  const temVencida = pendentes.some((p) => p.status === "vencida");
  const cor = temVencida ? t.danger : t.accent;
  return (
    <div data-card="manutencao" style={{ background: `${cor}0D`, border: `1.5px solid ${cor}50`, borderRadius: 14, padding: "14px 16px", marginBottom: 18 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
        <Car size={16} color={cor} />
        <span style={{ fontSize: 13, fontWeight: 700, color: t.text }}>Manutenção de veículos</span>
        <span style={{ fontSize: 11, fontWeight: 700, color: cor, textTransform: "uppercase", letterSpacing: 0.3, marginLeft: "auto" }}>
          {pendentes.length} {pendentes.length === 1 ? "lembrete" : "lembretes"}
        </span>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(240px, 1fr))", gap: 8 }}>
        {pendentes.map((p) => {
          const c = corStatusLembrete(t, p.status);
          return (
            <button key={`${p.veiculo.id}-${p.lembrete.id}`} onClick={() => onVerVeiculo && onVerVeiculo(p.veiculo.id)} style={{ textAlign: "left", background: t.surface, border: `1px solid ${c}50`, borderRadius: 10, padding: "9px 11px", color: t.text, display: "flex", alignItems: "center", gap: 10 }}>
              <Wrench size={15} color={c} style={{ flexShrink: 0 }} />
              <span style={{ minWidth: 0, flex: 1 }}>
                <span style={{ display: "block", fontSize: 12.5, fontWeight: 700 }}>{p.lembrete.nome} · {p.veiculo.nome}</span>
                <span style={{ display: "block", fontSize: 11.5, color: c, fontWeight: 600 }}>
                  {p.motivo === "tempo"
                    ? (p.status === "vencida" ? `Vencida há ${fmtPrazoDias(p.faltamDias)}` : `Faltam ${fmtPrazoDias(p.faltamDias)}`)
                    : (p.status === "vencida" ? `Vencida há ${fmtKm(-p.faltam)}` : `Faltam ${fmtKm(p.faltam)}`)}
                  <span style={{ color: t.textMuted, fontWeight: 400 }}>{p.motivo === "tempo" ? ` · por prazo: fazer até ${dataBR(p.proximaData)}` : ` · agendar aos ${fmtKm(p.proxima)} (atual ${fmtKm(p.kmAtual)})`}</span>
                </span>
              </span>
              <ChevronRight size={14} color={t.textMuted} />
            </button>
          );
        })}
      </div>
    </div>
  );
}

const Dashboard = React.memo(function Dashboard({ t, db, onChange, onNovaTransacao, onVerTransacoes, onVerMetas, onVerVeiculo }) {
  const transacoes = db.transacoes || [];
  const ativas = transacoes.filter((tx) => tx.status !== "cancelado" && !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura));

  const hoje = new Date();
  const [mesSel, setMesSel] = useState(hoje.getMonth());
  const [anoSel, setAnoSel] = useState(hoje.getFullYear());
  const [abaLancamentos, setAbaLancamentos] = useState("Despesa"); // Despesa | Receita
  const [abaPendencias, setAbaPendencias] = useState("Despesa");
  const [verTodasPendencias, setVerTodasPendencias] = useState(false);
  const [ocultarValores, setOcultarValores] = useState(false);
  const [novaAnotacao, setNovaAnotacao] = useState("");
  const [filtroDonut, setFiltroDonut] = useState(""); // "" = todas as categorias
  const [modalTransferencia, setModalTransferencia] = useState(false);

  useEffect(() => { setVerTodasPendencias(false); }, [abaPendencias, mesSel, anoSel]);

  /* Metas do período escolhido (mesmas regras da tela Metas, agora por mês):
     em andamento aparece se já começou (1º aporte ≤ mês) e ainda não passou do prazo (data alvo ≥ mês);
     concluída só aparece no ano em que termina. */
  const ymSel = `${anoSel}-${String(mesSel + 1).padStart(2, "0")}`;
  const metasDoPeriodo = (db.metas || []).filter((m) => {
    if (m.status === "inativo") return false;
    if (metaEmAndamento(m)) {
      const iniciou = !m.primeiroAporte || String(m.primeiroAporte).slice(0, 7) <= ymSel;
      const naoVenceu = !m.dataAlvo || String(m.dataAlvo).slice(0, 7) >= ymSel;
      return iniciou && naoVenceu;
    }
    return anoDaMeta(m) === anoSel;
  });

  const somaMes = (tipo, ano, mes) => ativas
    .filter((tx) => tx.tipo === tipo && tx.data)
    .filter((tx) => { const [y, m] = tx.data.split("-").map(Number); return y === ano && (m - 1) === mes; })
    .reduce((s, tx) => s + (Number(tx.valor) || 0), 0) - (tipo === "Despesa" ? estornosFaturaMes(transacoes, ano, mes) : 0);

  /* No mês/ano vigente, usa o mesmo cálculo da página do cartão (ciclo em aberto com base em "hoje"),
     evitando que a fatura suma do resumo quando o dia de fechamento do mês corrente já passou
     (nesse caso os lançamentos recentes já pertencem ao ciclo que fecha no mês seguinte).
     Em meses passados/futuros explicitamente selecionados, mantém o cálculo por mês de fechamento. */
  const isMesVigente = anoSel === hoje.getFullYear() && mesSel === hoje.getMonth();
  const faturaDoCartaoNoPainel = (cartao) =>
    isMesVigente ? faturaAbertaCartao(cartao, transacoes) : faturaMesCartao(cartao, transacoes, anoSel, mesSel);

  const meses6 = useMemo(() => {
    return Array.from({ length: 6 }, (_, i) => {
      const m = new Date(anoSel, mesSel - (5 - i), 1);
      return { mes: MESES[m.getMonth()], _ano: m.getFullYear(), _mes: m.getMonth() };
    });
  }, [anoSel, mesSel]);

  const mesesComValores = meses6.map((m) => ({
    mes: m.mes,
    receita: somaMes("Receita", m._ano, m._mes),
    despesa: somaMes("Despesa", m._ano, m._mes)
  }));

  let acumuladoReceita = 0, acumuladoDespesa = 0;
  const acumulado = mesesComValores.map((m) => {
    acumuladoReceita += m.receita;
    acumuladoDespesa += m.despesa;
    return { ...m, saldoAcumulado: acumuladoReceita - acumuladoDespesa };
  });

  const categoriasDespesa = ordenarPorNome(db.categorias.filter((c) => c.tipo === "Despesa" && c.status === "ativo"));

  const realizadoCategoriaMes = (categoriaId) => ativas
    .filter((tx) => tx.tipo === "Despesa" && tx.categoriaId === categoriaId)
    .filter((tx) => { if (!tx.data) return false; const [y, m] = tx.data.split("-").map(Number); return y === anoSel && (m - 1) === mesSel; })
    .reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const receitasMes = somaMes("Receita", anoSel, mesSel);
  const planejadoCategoria = (categoriaId) => metaEfetivaCategoria(db, categoriaId, anoSel, mesSel, receitasMes)?.planejado || 0;
  const despesasMes = somaMes("Despesa", anoSel, mesSel);
  const saldoAtual = receitasMes - despesasMes;

  const planejadoRealizado = categoriasDespesa
    .map((c) => {
      const planejado = planejadoCategoria(c.id);
      const realizado = realizadoCategoriaMes(c.id);
      const pct = planejado > 0 ? Math.round((realizado / planejado) * 100) : (realizado > 0 ? 100 : 0);
      return { categoria: c.nome, cor: c.cor, planejado, realizado, pct };
    })
    .filter((d) => d.planejado > 0 || d.realizado > 0)
    .sort((a, b) => b.realizado - a.realizado)
    .slice(0, 8);

  // Alerta de orçamento em destaque: sempre mostra as 4 classes da meta de alocação (Fixo/Variável/
  // Lazer/Investimentos — mesma meta 50/30/10/10 usada no gráfico "Despesas por categoria" do Analista
  // Financeiro), não só quando alguma estoura. Cada uma com seu status (dentro do previsto / atenção /
  // estourado / não cadastrada / sem receita) — diferente do card "Realizado vs Planejado" abaixo, que
  // usa o valor planejado manualmente e só lista quem já tem valor lançado ou planejado.
  // Aqui o "planejado" de referência não é mais o valor que o usuário digitou em Planejamento, e sim o
  // valor ideal calculado a partir da meta % sobre a receita do mês (mesma conta do gráfico) — assim o
  // "atual %" e o "meta %" mostrados batem exatamente com os do gráfico.
  const ORDEM_CLASSES_ALERTA = ["FIXO", "VARIAVEL", "LAZER", "INVESTIMENTOS"];
  const LABEL_CLASSES_ALERTA = { FIXO: "FIXO", VARIAVEL: "VARIÁVEL", LAZER: "LAZER", INVESTIMENTOS: "INVESTIMENTOS" };
  const alertasOrcamento = ORDEM_CLASSES_ALERTA.map((chave) => {
    const cat = categoriasDespesa.find((c) => normalizarNomeCategoria(c.nome) === chave);
    // Meta % vem da aba Planejamento; sem % definido lá, usa o padrão 50/30/10/10
    const metaDef = cat ? metaEfetivaCategoria(db, cat.id, anoSel, mesSel, receitasMes) : null;
    const metaPct = metaDef && metaDef.origem !== "valor" ? metaDef.pct : (METAS_IDEAIS_CATEGORIA[chave] ?? 0);
    if (!cat) return { classe: chave, categoria: LABEL_CLASSES_ALERTA[chave], cor: null, metaPct, atualPct: 0, realizado: 0, idealValor: 0, status: "nao-cadastrada" };
    const realizado = realizadoCategoriaMes(cat.id);
    if (receitasMes <= 0) return { classe: chave, categoria: cat.nome, cor: cat.cor, metaPct, atualPct: 0, realizado, idealValor: 0, status: "sem-receita" };
    // Status calculado com o % exato (sem arredondar) — antes 9,6% arredondava pra 10% e já contava como estourado.
    const atualPctExato = (realizado / receitasMes) * 100;
    const atualPctRedondo = Math.round(atualPctExato);
    // Se o arredondamento esconder a diferença pra meta (ex.: 10,4% virando 10%), mostra 1 casa decimal.
    const atualPct = (atualPctRedondo === metaPct && Math.abs(atualPctExato - metaPct) >= 0.05)
      ? atualPctExato.toFixed(1).replace(".", ",") : atualPctRedondo;
    const idealValor = receitasMes * (metaPct / 100);
    const razao = metaPct > 0 ? (atualPctExato / metaPct) * 100 : (atualPctExato > 0 ? 100 : 0);
    // Investimentos funciona ao contrário: passar da meta é bom. Não conta como estouro/atenção no resumo.
    const status = chave === "INVESTIMENTOS"
      ? (razao >= 100 ? "meta-atingida" : "abaixo-meta")
      : razao > 100 ? "estourado" : razao >= 80 ? "atencao" : "ok";
    return { classe: chave, categoria: cat.nome, cor: cat.cor, metaPct, atualPct, realizado, idealValor, status };
  });
  // Categorias (fora as 4 classes acima) que passaram — ou estão perto de passar — do valor planejado no mês
  const categoriasAcimaPlanejado = categoriasDespesa
    .filter((c) => !ORDEM_CLASSES_ALERTA.includes(normalizarNomeCategoria(c.nome)))
    .map((c) => { const planejado = planejadoCategoria(c.id); const realizado = realizadoCategoriaMes(c.id); return { id: c.id, nome: c.nome, cor: c.cor, planejado, realizado, pct: planejado > 0 ? (realizado / planejado) * 100 : 0 }; })
    .filter((c) => c.planejado > 0 && c.pct >= 80)
    .sort((a, b) => b.pct - a.pct);
  // Classes que estouraram a meta: quais subcategorias mais pesaram no mês
  const detalheEstouro = alertasOrcamento.filter((a) => a.status === "estourado" && a.realizado > 0).map((a) => {
    const cat = categoriasDespesa.find((c) => normalizarNomeCategoria(c.nome) === a.classe);
    const porSub = new Map();
    ativas.filter((tx) => tx.tipo === "Despesa" && tx.categoriaId === cat?.id && tx.data && Number(tx.data.slice(0, 4)) === anoSel && Number(tx.data.slice(5, 7)) - 1 === mesSel)
      .forEach((tx) => { const k = tx.subcategoriaId || ""; porSub.set(k, (porSub.get(k) || 0) + (Number(tx.valor) || 0)); });
    const subs = [...porSub.entries()].map(([k, valor]) => ({ nome: k ? ((db.subcategorias || []).find((x) => x.id === k)?.nome || "SEM SUBCATEGORIA") : "SEM SUBCATEGORIA", valor })).sort((x, y) => y.valor - x.valor).slice(0, 4);
    return { ...a, excesso: Math.max(0, a.realizado - a.idealValor), subs };
  });
  const severidadeGeralOrcamento = alertasOrcamento.some((a) => a.status === "estourado") ? "estourado"
    : alertasOrcamento.some((a) => a.status === "atencao") ? "atencao" : "ok";

  const areaAnual = Array.from({ length: 12 }, (_, i) => ({
    mes: MESES[i],
    receita: somaMes("Receita", anoSel, i),
    despesa: somaMes("Despesa", anoSel, i)
  }));

  const percentualDespesaReceita = receitasMes > 0 ? Math.round((despesasMes / receitasMes) * 100) : (despesasMes > 0 ? 100 : 0);
  const alertaOrcamento = percentualDespesaReceita >= 80;

  // Comparativo por categoria: mês selecionado vs mesmo cálculo no mês anterior — usado no alerta de despesas/receita
  const realizadoCategoriaEmMes = (categoriaId, ano, mes) => ativas
    .filter((tx) => tx.tipo === "Despesa" && tx.categoriaId === categoriaId)
    .filter((tx) => { if (!tx.data) return false; const [y, m] = tx.data.split("-").map(Number); return y === ano && (m - 1) === mes; })
    .reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const mesAnteriorRef = new Date(anoSel, mesSel - 1, 1);
  const comparativoCategorias = categoriasDespesa
    .map((c) => {
      const atual = realizadoCategoriaEmMes(c.id, anoSel, mesSel);
      const anterior = realizadoCategoriaEmMes(c.id, mesAnteriorRef.getFullYear(), mesAnteriorRef.getMonth());
      const variacaoPct = anterior > 0 ? ((atual - anterior) / anterior) * 100 : (atual > 0 ? null : 0); // null = categoria nova (sem base pra comparar)
      return { nome: c.nome, atual, anterior, variacaoPct };
    })
    .filter((d) => d.atual > 0)
    .sort((a, b) => b.atual - a.atual)
    .slice(0, 3);

  const percentualPorCategoria = categoriasDespesa
    .map((c) => {
      const realizado = realizadoCategoriaMes(c.id);
      const pct = receitasMes > 0 ? Math.round((realizado / receitasMes) * 100) : 0;
      return { categoria: c.nome, cor: c.cor, pct, realizado };
    })
    .filter((d) => d.realizado > 0)
    .sort((a, b) => b.pct - a.pct);

  const pieData = categoriasDespesa
    .map((c) => ({ name: c.nome, value: realizadoCategoriaMes(c.id), color: c.cor }))
    .filter((d) => d.value > 0);

  const PALETA_DONUT = [t.primary, t.danger, t.accent, "#E87BA4", "#1BAF7A", "#4A3AA7"];
  const subcategoriasDoFiltro = filtroDonut ? ordenarPorNome(db.subcategorias.filter((s) => s.categoriaId === filtroDonut && s.status === "ativo")) : [];
  const donutData = !filtroDonut
    ? pieData
    : subcategoriasDoFiltro
        .map((s, i) => ({
          name: s.nome,
          value: ativas.filter((tx) => tx.tipo === "Despesa" && tx.subcategoriaId === s.id)
            .filter((tx) => { if (!tx.data) return false; const [y, m] = tx.data.split("-").map(Number); return y === anoSel && (m - 1) === mesSel; })
            .reduce((s2, tx) => s2 + (Number(tx.valor) || 0), 0),
          color: PALETA_DONUT[i % PALETA_DONUT.length]
        }))
        .filter((d) => d.value > 0);
  const totalDonut = donutData.reduce((s, d) => s + d.value, 0);

  const contasAtivas = db.contas.filter((c) => c.status === "ativo");
  const somaPorTipo = (tipos) => contasAtivas.filter((c) => tipos.includes(c.tipoConta)).reduce((s, c) => s + saldoConta(c, db.transacoes), 0);

  const patrimonioLiquido = somaPorTipo(["Corrente"]);
  const reservaEmergencia = somaPorTipo(["Poupança", "Caixinhas"]);
  const patrimonioInvestido = (db.ativos || []).filter((a) => a.status !== "inativo").reduce((s, a) => s + saldoAtivo(a), 0);
  const saldoTotalContas = contasAtivas.reduce((s, c) => s + saldoConta(c, db.transacoes), 0);

  const transacoesDoMes = ativas.filter((tx) => { if (!tx.data) return false; const [y, m] = tx.data.split("-").map(Number); return y === anoSel && (m - 1) === mesSel; });

  const lancamentos = transacoesDoMes
    .filter((tx) => tx.tipo === abaLancamentos)
    .sort((a, b) => (b.data || "").localeCompare(a.data || ""))
    .slice(0, 6);

  const pendencias = transacoesDoMes
    .filter((tx) => tx.tipo === abaPendencias && tx.status === "pendente")
    .sort((a, b) => (a.data || "").localeCompare(b.data || ""));

  // Lembretes da Semana — acompanha o mês/ano selecionado acima nos outros cards do painel: no mês vigente
  // usa a semana real (seg a dom) com base em hoje; em qualquer outro mês/ano navegado, usa a semana (seg a dom)
  // que contém o dia 1º daquele mês como referência.
  const refSemana = isMesVigente ? hoje : new Date(anoSel, mesSel, 1);
  const toISOSemana = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  const hojeStrLembrete = toISOSemana(refSemana);
  const { inicioSemana, fimSemana } = (() => {
    const diaSemana = refSemana.getDay(); // 0=Dom .. 6=Sáb
    const seg = new Date(refSemana); seg.setDate(refSemana.getDate() - ((diaSemana + 6) % 7));
    const dom = new Date(seg); dom.setDate(seg.getDate() + 6);
    return { inicioSemana: toISOSemana(seg), fimSemana: toISOSemana(dom) };
  })();
  const pendenciasSemana = ativas
    .filter((tx) => tx.status === "pendente" && tx.data && tx.data >= inicioSemana && tx.data <= fimSemana)
    .sort((a, b) => (a.data || "").localeCompare(b.data || ""));
  const despesasPendentesSemana = pendenciasSemana.filter((tx) => tx.tipo === "Despesa");
  const receitasPendentesSemana = pendenciasSemana.filter((tx) => tx.tipo === "Receita");
  const totalDespesasPendentesSemana = despesasPendentesSemana.reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const totalReceitasPendentesSemana = receitasPendentesSemana.reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const pizzaLembretesSemana = [
    { name: "Despesas pendentes", value: totalDespesasPendentesSemana, color: t.danger },
    { name: "Receitas pendentes", value: totalReceitasPendentesSemana, color: t.primary }
  ].filter((d) => d.value > 0);
  const urgenciaTx = (tx) => tx.data < hojeStrLembrete ? "atrasado" : (tx.data === hojeStrLembrete ? "hoje" : "semana");

  const cards = [
    { key: "resultado", label: "Resultado do Mês", sub: "receitas − despesas do mês", valor: saldoAtual, icon: Wallet, tone: saldoAtual < 0 ? t.danger : t.primary },
    { key: "receitas", label: "Receitas do Mês", valor: receitasMes, icon: TrendingUp, tone: t.primary },
    { key: "despesas", label: "Despesas do Mês", valor: despesasMes, icon: TrendingDown, tone: t.danger },
    { key: "saldoContas", label: "Saldo Total das Contas", sub: ocultarValores ? "dinheiro que está nas contas" : `Corrente ${fmtBRL(patrimonioLiquido)} · Reservas ${fmtBRL(reservaEmergencia)}${Math.abs(saldoTotalContas - patrimonioLiquido - reservaEmergencia) >= 0.005 ? ` · Outras ${fmtBRL(saldoTotalContas - patrimonioLiquido - reservaEmergencia)}` : ""}`, valor: saldoTotalContas, icon: Landmark, tone: t.primary },
    { key: "investido", label: "Patrimônio Investido", valor: patrimonioInvestido, icon: LineChartIcon, tone: t.primary }
  ];

  const salvarAnotacao = () => {
    if (!novaAnotacao.trim() || !onChange) return;
    const nova = { id: uid(), texto: novaAnotacao.trim(), criadoEm: nowISO() };
    onChange({ ...db, anotacoes: [nova, ...(db.anotacoes || [])] });
    setNovaAnotacao("");
  };
  const removerAnotacao = (id) => {
    if (!onChange) return;
    onChange({ ...db, anotacoes: (db.anotacoes || []).filter((a) => a.id !== id) });
  };

  const confirmarTransferencia = ({ contaOrigemId, contaDestinoId, valor, data }) => {
    if (!onChange) return;
    let categorias = [...db.categorias];
    let catDespesa = categorias.find((c) => c.tipo === "Despesa" && c.nome.trim().toUpperCase() === "TRANSFERÊNCIA ENTRE CONTAS");
    let catReceita = categorias.find((c) => c.tipo === "Receita" && c.nome.trim().toUpperCase() === "TRANSFERÊNCIA ENTRE CONTAS");
    if (!catDespesa) {
      catDespesa = { id: uid(), nome: "Transferência entre Contas", tipo: "Despesa", cor: "#6B7280", icone: "ArrowLeftRight", status: "ativo" };
      categorias.push(catDespesa);
    }
    if (!catReceita) {
      catReceita = { id: uid(), nome: "Transferência entre Contas", tipo: "Receita", cor: "#6B7280", icone: "ArrowLeftRight", status: "ativo" };
      categorias.push(catReceita);
    }

    const contaOrigem = db.contas.find((c) => c.id === contaOrigemId);
    const contaDestino = db.contas.find((c) => c.id === contaDestinoId);

    const txDespesa = {
      id: uid(), tipo: "Despesa", descricao: `TRANSFERÊNCIA PARA ${contaDestino?.nomeConta || ""}`.trim(),
      valor, data, origemTipo: "conta", origemId: contaOrigemId, categoriaId: catDespesa.id, subcategoriaId: null,
      dataInclusao: null, dataRecebimento: null, status: "concluido"
    };
    const txReceita = {
      id: uid(), tipo: "Receita", descricao: `TRANSFERÊNCIA DE ${contaOrigem?.nomeConta || ""}`.trim(),
      valor, data, origemTipo: "conta", origemId: contaDestinoId, categoriaId: catReceita.id, subcategoriaId: null,
      dataInclusao: data, dataRecebimento: data, status: "concluido"
    };

    const next = { ...db, categorias, transacoes: [...db.transacoes, txDespesa, txReceita] };
    onChange(next, { tipoOperacao: "criação", entidade: "Transferência", entidadeId: txDespesa.id, detalhe: `${contaOrigem?.nomeConta || ""} → ${contaDestino?.nomeConta || ""}: ${fmtBRL(valor)}` });
    setModalTransferencia(false);
  };

  return (
    <div>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12, marginBottom: 16 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 6, background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, padding: 4, boxShadow: t.shadow }}>
          <select value={mesSel} onChange={(e) => setMesSel(Number(e.target.value))} style={{ ...selectStyle(t), border: "none", padding: "6px 8px", fontWeight: 600, fontSize: 13, minWidth: 118, flex: "none" }}>
            {MESES_LONGOS.map((m, i) => <option key={m} value={i}>{m}</option>)}
          </select>
          <div style={{ width: 1, height: 18, background: t.border }} />
          <select value={anoSel} onChange={(e) => setAnoSel(Number(e.target.value))} style={{ ...selectStyle(t), border: "none", padding: "6px 8px", fontWeight: 600, fontSize: 13, minWidth: 66, flex: "none" }}>
            {Array.from({ length: 6 }, (_, i) => hoje.getFullYear() - 3 + i).map((a) => <option key={a} value={a}>{a}</option>)}
          </select>
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <button onClick={() => setOcultarValores((s) => !s)} title={ocultarValores ? "Mostrar valores" : "Ocultar valores"}
            style={{ display: "flex", alignItems: "center", gap: 7, border: `1px solid ${t.border}`, background: t.surface, color: t.textMuted, borderRadius: 9, padding: "9px 12px", fontSize: 12.5, fontWeight: 500 }}>
            {ocultarValores ? <EyeOff size={14} /> : <Eye size={14} />}
          </button>
          <button onClick={() => onNovaTransacao && onNovaTransacao("Receita")} style={{ display: "flex", alignItems: "center", gap: 7, background: t.primary, color: t.primaryText, border: "none", borderRadius: 9, padding: "9px 16px", fontSize: 13, fontWeight: 600 }}>
            <ArrowUpCircle size={15} /> Receita
          </button>
          <button onClick={() => onNovaTransacao && onNovaTransacao("Despesa")} style={{ display: "flex", alignItems: "center", gap: 7, background: t.danger, color: "#fff", border: "none", borderRadius: 9, padding: "9px 16px", fontSize: 13, fontWeight: 600 }}>
            <ArrowDownCircle size={15} /> Despesa
          </button>
          <button onClick={() => setModalTransferencia(true)} style={{ display: "flex", alignItems: "center", gap: 7, background: t.sidebarBg, color: t.sidebarText, border: "none", borderRadius: 9, padding: "9px 16px", fontSize: 13, fontWeight: 600 }}>
            <ArrowLeftRight size={15} /> Transferência
          </button>
        </div>
      </div>

      {modalTransferencia && <ModalTransferencia t={t} db={db} onClose={() => setModalTransferencia(false)} onConfirmar={confirmarTransferencia} />}

      <style>{`.cards-resumo{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:14px;margin-bottom:18px}
        @media (max-width:1100px){.cards-resumo{grid-template-columns:repeat(3,minmax(0,1fr))}}
        @media (max-width:640px){.cards-resumo{grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}.cards-resumo>:last-child{grid-column:1/-1}.cards-resumo>div{padding:13px 14px!important}.cards-resumo .mono{font-size:17px!important}}`}</style>
      <div className="cards-resumo">
        {cards.map((c) => (
          <div key={c.label} data-card={c.key} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "16px 18px", boxShadow: t.shadow }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
              <span style={{ fontSize: 12.5, color: t.textMuted, fontWeight: 600 }}>{c.label}</span>
              <div style={{ width: 30, height: 30, borderRadius: 8, background: `${c.tone}18`, display: "flex", alignItems: "center", justifyContent: "center" }}>
                <c.icon size={15} color={c.tone} />
              </div>
            </div>
            <div className="mono" style={{ fontSize: 21, fontWeight: 600 }}>{ocultarValores ? "••••••" : fmtBRL(c.valor)}</div>
            {c.sub && <div style={{ fontSize: 10.5, color: t.textMuted, marginTop: 5, lineHeight: 1.35 }}>{c.sub}</div>}
          </div>
        ))}
      </div>

      {(() => {
        const oc = new Set(getAparencia(db).cardsOcultos || []);
        if (!oc.size) return null;
        const css = [...oc].map((k) => `[data-card="${k}"]{display:none !important}`);
        LINHAS_PAINEL.forEach((par) => { if (par.some((k) => oc.has(k)) && !par.every((k) => oc.has(k))) css.push(`.grid-2col:has(> [data-card="${par.find((k) => oc.has(k))}"]){grid-template-columns:1fr !important}`); else if (par.every((k) => oc.has(k))) css.push(`.grid-2col:has(> [data-card="${par[0]}"]){display:none !important}`); });
        const esq = ["lancamentos", "pendencias", "anotacoes"].every((k) => oc.has(k)), dir = ["saldoConta", "lembretesSemana"].every((k) => oc.has(k));
        if (esq) css.push('[data-colgroup="esq"]{display:none !important}.grid-2col:has(> [data-colgroup="esq"]){grid-template-columns:1fr !important}');
        if (dir) css.push('[data-colgroup="dir"]{display:none !important}.grid-2col:has(> [data-colgroup="dir"]){grid-template-columns:1fr !important}');
        if (esq && dir) css.push('.grid-2col:has(> [data-colgroup="esq"]){display:none !important}');
        const restantes = ["resultado", "receitas", "despesas", "saldoContas", "investido"].filter((k) => !oc.has(k)).length;
        if (restantes === 0) css.push(".cards-resumo{display:none !important}");
        else if (restantes < 5) css.push(`@media (min-width:900px){.cards-resumo{grid-template-columns:repeat(${restantes},minmax(0,1fr)) !important}}`);
        return <style>{css.join("")}</style>;
      })()}
      <BannerLembretesVeiculos t={t} db={db} onVerVeiculo={onVerVeiculo} />
      <BannerDespesasFixas t={t} db={db} onChange={onChange} />

      {(() => {
        const corSeveridade = severidadeGeralOrcamento === "estourado" ? t.danger : severidadeGeralOrcamento === "atencao" ? t.accent : t.primary;
        const CORES_STATUS = { estourado: t.danger, atencao: t.accent, ok: t.primary, "meta-atingida": t.primary, "abaixo-meta": t.textMuted, "sem-receita": t.textMuted, "nao-cadastrada": t.textMuted };
        const LABEL_STATUS = { estourado: "estourado", atencao: "atenção", ok: "dentro do previsto", "meta-atingida": "meta atingida", "abaixo-meta": "abaixo da meta", "sem-receita": "sem receita no mês", "nao-cadastrada": "categoria não cadastrada" };
        const qtdEstourado = alertasOrcamento.filter((a) => a.status === "estourado").length;
        const qtdAtencao = alertasOrcamento.filter((a) => a.status === "atencao").length;
        const plural = (n, singular, pluralForm) => `${n} ${n === 1 ? singular : pluralForm}`;
        const resumoSeveridade = qtdEstourado > 0 ? `${plural(qtdEstourado, "categoria estourada", "categorias estouradas")}`
          : qtdAtencao > 0 ? `${plural(qtdAtencao, "categoria em atenção", "categorias em atenção")}`
          : "tudo dentro do previsto";
        return (
          <div data-card="metaAtual" style={{ background: `${corSeveridade}0D`, border: `1.5px solid ${corSeveridade}50`, borderRadius: 14, padding: "14px 16px", marginBottom: 18 }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, marginBottom: 10, flexWrap: "wrap" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                <AlertTriangle size={16} color={corSeveridade} />
                <span style={{ fontSize: 13, fontWeight: 700, color: t.text }}>Meta x Atual em {MESES_LONGOS[mesSel]}</span>
              </div>
              <span style={{ fontSize: 11, fontWeight: 700, color: corSeveridade, textTransform: "uppercase", letterSpacing: 0.3 }}>{resumoSeveridade}</span>
            </div>
            <style>{`@media (max-width:640px){.meta-atual-grid{display:grid!important;grid-template-columns:repeat(2,minmax(0,1fr))}.meta-atual-grid>div{min-width:0!important}.meta-atual-grid .meta-nome{font-size:11.5px!important;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}}`}</style>
            <div className="meta-atual-grid" style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
              {alertasOrcamento.map((a) => {
                const cor = CORES_STATUS[a.status];
                const temNumeros = a.status === "estourado" || a.status === "atencao" || a.status === "ok" || a.status === "meta-atingida" || a.status === "abaixo-meta";
                const titulo = a.status === "nao-cadastrada" ? "Nenhuma categoria de despesa com esse nome cadastrada ainda"
                  : a.status === "sem-receita" ? "Lance alguma receita no mês para calcular o % sobre a receita"
                  : `${fmtBRL(a.realizado)} gastos (${a.atualPct}% da receita) — ideal: ${fmtBRL(a.idealValor)} (${fmtPct(a.metaPct)}%)`;
                return (
                  <div key={a.classe} title={titulo}
                    style={{ display: "flex", flexDirection: "column", gap: 2, background: t.surface, border: `1px solid ${cor}60`, borderRadius: 9, padding: "7px 12px", minWidth: 128, opacity: (a.status === "nao-cadastrada" || a.status === "sem-receita") ? 0.75 : 1 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 2 }}>
                      <span style={{ width: 8, height: 8, borderRadius: 3, background: a.cor || t.textMuted, flexShrink: 0 }} />
                      <span className="meta-nome" style={{ fontSize: 12.5, fontWeight: 600 }}>{a.categoria}</span>
                    </div>
                    {temNumeros ? (
                      <>
                        <div style={{ display: "flex", justifyContent: "space-between", gap: 10, fontSize: 11 }}>
                          <span style={{ color: t.textMuted, fontWeight: 600 }}>Meta</span>
                          <span className="mono" style={{ fontWeight: 700, color: t.textMuted }}>{fmtPct(a.metaPct)}%</span>
                        </div>
                        <div style={{ display: "flex", justifyContent: "space-between", gap: 10, fontSize: 11 }}>
                          <span style={{ color: t.textMuted, fontWeight: 600 }}>Atual</span>
                          <span className="mono" style={{ fontWeight: 700, color: cor }}>{a.atualPct}%</span>
                        </div>
                      </>
                    ) : (
                      <div style={{ display: "flex", justifyContent: "space-between", gap: 10, fontSize: 11 }}>
                        <span style={{ color: t.textMuted, fontWeight: 600 }}>Meta</span>
                        <span className="mono" style={{ fontWeight: 700, color: t.textMuted }}>{fmtPct(a.metaPct)}%</span>
                      </div>
                    )}
                    <span style={{ fontSize: 9, fontWeight: 700, color: cor, textTransform: "uppercase", letterSpacing: 0.3, marginTop: 2 }}>{LABEL_STATUS[a.status]}</span>
                  </div>
                );
              })}
            </div>
          </div>
        );
      })()}

      {detalheEstouro.length > 0 && (
        <div data-card="acimaMeta" style={{ background: `${t.danger}0D`, border: `1.5px solid ${t.danger}50`, borderRadius: 14, padding: "14px 16px", marginBottom: 18 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
            <AlertTriangle size={16} color={t.danger} />
            <span style={{ fontSize: 13, fontWeight: 700 }}>Acima da meta — o que mais pesou</span>
            <span style={{ fontSize: 11, color: t.textMuted, marginLeft: "auto" }}>{MESES_LONGOS[mesSel]}/{anoSel}</span>
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(260px, 1fr))", gap: 8 }}>
            {detalheEstouro.map((d) => (
              <div key={d.classe} style={{ background: t.surface, border: `1px solid ${t.danger}50`, borderRadius: 10, padding: "10px 12px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", gap: 8, fontSize: 12.5, fontWeight: 700 }}>
                  <span>{d.categoria}</span>
                  <span className="mono" style={{ color: t.danger }}>{ocultarValores ? "••••" : `+${fmtBRL(d.excesso)}`}</span>
                </div>
                <div style={{ fontSize: 11, color: t.textMuted, margin: "2px 0 7px" }}>{d.atualPct}% da receita (meta {fmtPct(d.metaPct)}%){ocultarValores ? "" : ` · ${fmtBRL(d.realizado)} de ${fmtBRL(d.idealValor)}`}</div>
                {d.subs.map((x) => (
                  <div key={x.nome} style={{ display: "flex", justifyContent: "space-between", gap: 8, fontSize: 11.5, padding: "2px 0" }}>
                    <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{x.nome}</span>
                    <span className="mono" style={{ color: t.textMuted }}>{ocultarValores ? "••••" : fmtBRL(x.valor)}</span>
                  </div>
                ))}
              </div>
            ))}
          </div>
        </div>
      )}

      {categoriasAcimaPlanejado.length > 0 && (() => {
        const temEstouro = categoriasAcimaPlanejado.some((c) => c.pct > 100);
        const cor = temEstouro ? t.danger : t.accent;
        return (
          <div data-card="acimaMeta" style={{ background: `${cor}0D`, border: `1.5px solid ${cor}50`, borderRadius: 14, padding: "14px 16px", marginBottom: 18 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
              <AlertTriangle size={16} color={cor} />
              <span style={{ fontSize: 13, fontWeight: 700 }}>Categorias acima do planejado</span>
              <span style={{ fontSize: 11, color: t.textMuted, marginLeft: "auto" }}>{MESES_LONGOS[mesSel]}/{anoSel}</span>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(240px, 1fr))", gap: 8 }}>
              {categoriasAcimaPlanejado.map((c) => {
                const estourou = c.pct > 100; const cc = estourou ? t.danger : t.accent;
                return (
                  <div key={c.id} style={{ background: t.surface, border: `1px solid ${cc}50`, borderRadius: 10, padding: "9px 11px" }}>
                    <div style={{ display: "flex", justifyContent: "space-between", gap: 8, fontSize: 12.5, fontWeight: 700 }}>
                      <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{c.nome}</span>
                      <span className="mono" style={{ color: cc }}>{Math.round(c.pct)}%</span>
                    </div>
                    <div style={{ height: 5, borderRadius: 3, background: t.surfaceAlt, margin: "6px 0", overflow: "hidden" }}><div style={{ width: `${Math.min(100, c.pct)}%`, height: "100%", background: cc }} /></div>
                    <div style={{ fontSize: 11, color: t.textMuted }}>
                      {ocultarValores ? "••••" : `${fmtBRL(c.realizado)} de ${fmtBRL(c.planejado)}`} · <strong style={{ color: cc }}>{estourou ? (ocultarValores ? "estourou" : `estourou ${fmtBRL(c.realizado - c.planejado)}`) : "perto do limite"}</strong>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        );
      })()}

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.3fr 1fr", gap: 14, marginBottom: 14 }}>
        <div data-colgroup="esq" style={{ display: "flex", flexDirection: "column", gap: 14 }}>
          <div data-card="lancamentos" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12, flexWrap: "wrap", gap: 8 }}>
              <SectionTitle t={t} title="Lançamentos" icon={Receipt} />
              <div style={{ display: "flex", gap: 6, background: t.surfaceAlt, padding: 3, borderRadius: 9 }}>
                {["Despesa", "Receita"].map((op) => (
                  <button key={op} onClick={() => setAbaLancamentos(op)} style={{ padding: "5px 12px", borderRadius: 7, border: "none", fontSize: 11.5, fontWeight: 600, background: abaLancamentos === op ? (op === "Despesa" ? t.danger : t.primary) : "transparent", color: abaLancamentos === op ? "#fff" : t.textMuted }}>
                    {op === "Despesa" ? "Despesas" : "Receitas"}
                  </button>
                ))}
              </div>
            </div>
            {lancamentos.length === 0 ? (
              <EmptyState t={t} text={`Nenhuma ${abaLancamentos === "Despesa" ? "despesa" : "receita"} lançada em ${MESES_LONGOS[mesSel]}.`} />
            ) : (
              <div style={{ display: "flex", flexDirection: "column" }}>
                {lancamentos.map((tx) => (
                  <div key={tx.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, padding: "10px 0", borderBottom: `1px solid ${t.border}` }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 10, minWidth: 0 }}>
                      <div style={{ width: 30, height: 30, borderRadius: 8, background: tx.tipo === "Receita" ? `${t.primary}18` : `${t.danger}18`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                        {tx.tipo === "Receita" ? <ArrowUpCircle size={14} color={t.primary} /> : <ArrowDownCircle size={14} color={t.danger} />}
                      </div>
                      <div style={{ minWidth: 0 }}>
                        <div style={{ fontSize: 12.5, fontWeight: 500, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", maxWidth: 220 }}>{tx.descricao}</div>
                        <div className="mono" style={{ fontSize: 10.5, color: t.textMuted }}>{dataBR(tx.data)}</div>
                      </div>
                    </div>
                    <div className="mono" style={{ fontSize: 13, fontWeight: 600, color: tx.tipo === "Receita" ? t.primary : t.danger, whiteSpace: "nowrap" }}>
                      {tx.tipo === "Receita" ? "+" : "−"} {ocultarValores ? "••••" : fmtBRL(tx.valor)}
                    </div>
                  </div>
                ))}
              </div>
            )}
            <button onClick={() => onVerTransacoes && onVerTransacoes()} style={{ marginTop: 12, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600 }}>Ver todas as transações →</button>
          </div>

          <div data-card="pendencias" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12, flexWrap: "wrap", gap: 8 }}>
              <SectionTitle t={t} title="Pendências" icon={CalendarClock} />
              <div style={{ display: "flex", gap: 6, background: t.surfaceAlt, padding: 3, borderRadius: 9 }}>
                {["Despesa", "Receita"].map((op) => (
                  <button key={op} onClick={() => setAbaPendencias(op)} style={{ padding: "5px 12px", borderRadius: 7, border: "none", fontSize: 11.5, fontWeight: 600, background: abaPendencias === op ? (op === "Despesa" ? t.danger : t.primary) : "transparent", color: abaPendencias === op ? "#fff" : t.textMuted }}>
                    {op === "Despesa" ? "Despesas" : "Receitas"}
                  </button>
                ))}
              </div>
            </div>
            {pendencias.length === 0 ? (
              <div style={{ display: "flex", flexDirection: "column", alignItems: "center", textAlign: "center", padding: "22px 10px", gap: 8 }}>
                <PartyPopper size={28} color={t.primary} />
                <div style={{ fontSize: 12.5, color: t.textMuted }}>Você não possui nenhuma pendência em {MESES_LONGOS[mesSel]}!</div>
              </div>
            ) : (() => {
              const LIMITE_PENDENCIAS = 6;
              const pendenciasExibidas = verTodasPendencias ? pendencias : pendencias.slice(0, LIMITE_PENDENCIAS);
              return (
                <>
                  <div style={{ display: "flex", flexDirection: "column", overflowY: verTodasPendencias ? "auto" : "visible", maxHeight: verTodasPendencias ? 320 : "none" }}>
                    {pendenciasExibidas.map((tx) => (
                      <div key={tx.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, padding: "9px 0", borderBottom: `1px solid ${t.border}` }}>
                        <div style={{ fontSize: 12.5 }}>{tx.descricao}</div>
                        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                          <span className="mono" style={{ fontSize: 10.5, color: t.textMuted }}>{dataBR(tx.data)}</span>
                          <span className="mono" style={{ fontSize: 12.5, fontWeight: 600 }}>{ocultarValores ? "••••" : fmtBRL(tx.valor)}</span>
                        </div>
                      </div>
                    ))}
                  </div>
                  {pendencias.length > LIMITE_PENDENCIAS && (
                    <button onClick={() => setVerTodasPendencias(!verTodasPendencias)} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600, marginTop: 10, cursor: "pointer", padding: 0 }}>
                      {verTodasPendencias ? "Exibir menos" : `Exibir mais (${pendencias.length - LIMITE_PENDENCIAS})`}
                      <ChevronRight size={13} style={{ transform: verTodasPendencias ? "rotate(-90deg)" : "rotate(90deg)", transition: "transform .15s" }} />
                    </button>
                  )}
                </>
              );
            })()}
          </div>

          <div data-card="anotacoes" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, flex: 1 }}>
            <SectionTitle t={t} title="Anotações" icon={StickyNote} />
            <div style={{ display: "flex", gap: 6, marginBottom: 12 }}>
              <input value={novaAnotacao} onChange={(e) => setNovaAnotacao(aplicaCaixa(e.target.value))} onKeyDown={(e) => { if (e.key === "Enter") salvarAnotacao(); }} placeholder="ADICIONAR ANOTAÇÃO…" style={{ ...inputStyle(t), textTransform: "var(--tt-input)", border: `1px solid ${t.border}`, borderRadius: 8, padding: "8px 10px" }} />
              <button onClick={salvarAnotacao} disabled={!novaAnotacao.trim()} style={{ ...btnPrimary(t), padding: "8px 12px", opacity: novaAnotacao.trim() ? 1 : 0.5 }}><Plus size={14} /></button>
            </div>
            {(db.anotacoes || []).length === 0 ? (
              <div style={{ fontSize: 12, color: t.textMuted }}>Nenhuma anotação ainda.</div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 8, maxHeight: 180, overflowY: "auto" }}>
                {(db.anotacoes || []).map((a) => (
                  <div key={a.id} style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 8, background: t.surfaceAlt, borderRadius: 9, padding: "8px 10px" }}>
                    <span style={{ fontSize: 12, lineHeight: 1.4 }}>{a.texto}</span>
                    <button onClick={() => removerAnotacao(a.id)} style={{ background: "none", border: "none", color: t.textMuted, flexShrink: 0 }}><X size={12} /></button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>

        <div data-colgroup="dir" style={{ display: "flex", flexDirection: "column", gap: 14 }}>
          <div data-card="saldoConta" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
              <SectionTitle t={t} title="Saldo por Conta" icon={Wallet} />
              <span className="mono" style={{ fontSize: 12, color: t.textMuted }}>Total: {ocultarValores ? "••••" : fmtBRL(saldoTotalContas)}</span>
            </div>
            {contasAtivas.length === 0 ? (
              <EmptyState t={t} text="Nenhuma conta cadastrada ainda." />
            ) : (
              <div style={{ overflowX: "auto", overflowY: "hidden" }}>
                <div style={{ minWidth: Math.max(240, contasAtivas.length * 90) }}>
                  <ResponsiveContainer width="100%" height={180}>
                    <BarChart data={contasAtivas.map((c) => ({ nome: c.nomeConta, saldo: saldoConta(c, db.transacoes) }))}>
                      <CartesianGrid stroke={t.border} vertical={false} />
                      <XAxis dataKey="nome" tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={{ stroke: t.border }} tickLine={false} interval={0} angle={-15} textAnchor="end" height={40} />
                      <YAxis hide />
                      <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => (ocultarValores ? "••••" : fmtBRL(v))} />
                      <Bar dataKey="saldo" fill={t.primary} radius={[6, 6, 0, 0]} barSize={28} isAnimationActive={false} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>
            )}
          </div>

          <div data-card="lembretesSemana" style={{ background: t.surface, border: `2px solid ${t.accent}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, flex: 1 }}>
            <SectionTitle t={t} title="Lembretes da Semana" icon={Bell} />
            <div style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 14px" }}>{dataBR(inicioSemana)} a {dataBR(fimSemana)}</div>

            {pizzaLembretesSemana.length > 0 && (
              <div style={{ display: "flex", alignItems: "center", gap: 16, marginBottom: 16 }}>
                <ResponsiveContainer width={110} height={110}>
                  <PieChart>
                    <Pie data={pizzaLembretesSemana} dataKey="value" nameKey="name" innerRadius={30} outerRadius={52} paddingAngle={3} isAnimationActive={false}>
                      {pizzaLembretesSemana.map((d, i) => <Cell key={i} fill={d.color} />)}
                    </Pie>
                    <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                  </PieChart>
                </ResponsiveContainer>
                <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  <div>
                    <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 11.5, color: t.textMuted }}>
                      <span style={{ width: 8, height: 8, borderRadius: "50%", background: t.danger, flexShrink: 0 }} /> Despesas pendentes
                    </div>
                    <div className="mono" style={{ fontSize: 15, fontWeight: 700, color: t.danger }}>{ocultarValores ? "••••" : fmtBRL(totalDespesasPendentesSemana)}</div>
                  </div>
                  <div>
                    <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 11.5, color: t.textMuted }}>
                      <span style={{ width: 8, height: 8, borderRadius: "50%", background: t.primary, flexShrink: 0 }} /> Receitas pendentes
                    </div>
                    <div className="mono" style={{ fontSize: 15, fontWeight: 700, color: t.primary }}>{ocultarValores ? "••••" : fmtBRL(totalReceitasPendentesSemana)}</div>
                  </div>
                </div>
              </div>
            )}

            {pendenciasSemana.length === 0 ? (
              <div style={{ display: "flex", flexDirection: "column", alignItems: "center", textAlign: "center", padding: "16px 10px", gap: 8 }}>
                <PartyPopper size={24} color={t.primary} />
                <div style={{ fontSize: 12.5, color: t.textMuted }}>Nenhum lembrete pendente para esta semana!</div>
              </div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 8, maxHeight: 280, overflowY: "auto" }}>
                {pendenciasSemana.map((tx) => {
                  const urg = urgenciaTx(tx);
                  const corBorda = tx.tipo === "Despesa" ? t.danger : t.primary;
                  return (
                    <div key={tx.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, padding: "8px 10px", background: t.surfaceAlt, borderRadius: 9, borderLeft: `3px solid ${corBorda}` }}>
                      <div style={{ minWidth: 0 }}>
                        <div style={{ fontSize: 12.5, fontWeight: 600, color: t.text, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{tx.descricao}</div>
                        <div style={{ display: "flex", alignItems: "center", gap: 6, marginTop: 3 }}>
                          <span className="mono" style={{ fontSize: 10.5, color: t.textMuted }}>{dataBR(tx.data)}</span>
                          <span style={{
                            fontSize: 9.5, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.3, padding: "1px 6px", borderRadius: 5,
                            background: urg === "atrasado" ? `${t.danger}22` : urg === "hoje" ? `${t.accent}22` : `${t.textMuted}18`,
                            color: urg === "atrasado" ? t.danger : urg === "hoje" ? t.accent : t.textMuted
                          }}>
                            {urg === "atrasado" ? "Atrasado" : urg === "hoje" ? "Hoje" : "Esta semana"}
                          </span>
                        </div>
                      </div>
                      <span className="mono" style={{ fontSize: 12.5, fontWeight: 700, color: corBorda, flexShrink: 0 }}>{ocultarValores ? "••••" : fmtBRL(tx.valor)}</span>
                    </div>
                  );
                })}
              </div>
            )}
          </div>

        </div>
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.6fr 1fr", gap: 14, marginBottom: 14 }}>
        <ChartCard t={t} cardId="receitasDespesas" title="Receitas e Despesas" subtitle={`Ano de ${anoSel}`}>
          <ResponsiveContainer width="100%" height={230}>
            <AreaChart data={areaAnual}>
              <defs>
                <linearGradient id="gradReceita" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor={t.primary} stopOpacity={0.35} />
                  <stop offset="95%" stopColor={t.primary} stopOpacity={0} />
                </linearGradient>
                <linearGradient id="gradDespesa" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor={t.danger} stopOpacity={0.35} />
                  <stop offset="95%" stopColor={t.danger} stopOpacity={0} />
                </linearGradient>
              </defs>
              <CartesianGrid stroke={t.border} vertical={false} />
              <XAxis dataKey="mes" tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={{ stroke: t.border }} tickLine={false} />
              <YAxis tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} />
              <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
              <Legend wrapperStyle={{ fontSize: 12, color: t.text }} />
              <Area type="monotone" dataKey="receita" name="Receita" stroke={t.primary} fill="url(#gradReceita)" strokeWidth={2} isAnimationActive={false} />
              <Area type="monotone" dataKey="despesa" name="Despesa" stroke={t.danger} fill="url(#gradDespesa)" strokeWidth={2} isAnimationActive={false} />
            </AreaChart>
          </ResponsiveContainer>
        </ChartCard>

        <ChartCard t={t} cardId="pctDespesas" title="% Despesas em relação às Receitas" subtitle={MESES_LONGOS[mesSel]}>
          <div style={{ position: "relative", height: 150 }}>
            <ResponsiveContainer width="100%" height="100%">
              <RadialBarChart innerRadius="72%" outerRadius="100%" barSize={14} data={[{ value: Math.min(percentualDespesaReceita, 100), fill: alertaOrcamento ? t.danger : t.primary }]} startAngle={90} endAngle={-270}>
                <RadialBar dataKey="value" background={{ fill: t.surfaceAlt }} cornerRadius={8} isAnimationActive={false} />
              </RadialBarChart>
            </ResponsiveContainer>
            <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column" }}>
              <span className="mono" style={{ fontSize: 26, fontWeight: 700, color: alertaOrcamento ? t.danger : t.primary }}>{percentualDespesaReceita}%</span>
            </div>
          </div>
          {alertaOrcamento && (
            <div style={{ display: "flex", flexDirection: "column", gap: 8, background: `${t.danger}15`, border: `1px solid ${t.danger}40`, borderRadius: 10, padding: "10px 12px", marginTop: 8 }}>
              <div style={{ display: "flex", gap: 8 }}>
                <AlertTriangle size={15} color={t.danger} style={{ flexShrink: 0, marginTop: 1 }} />
                <div>
                  <div style={{ fontSize: 11.5, fontWeight: 700, color: t.danger }}>CUIDADO</div>
                  <div style={{ fontSize: 11, color: t.textMuted }}>Suas despesas já consomem {percentualDespesaReceita}% da receita do mês — revise o planejamento para não estourar o orçamento.</div>
                </div>
              </div>
              {comparativoCategorias.length > 0 && (
                <div style={{ borderTop: `1px solid ${t.danger}30`, paddingTop: 8, display: "flex", flexDirection: "column", gap: 5 }}>
                  <div style={{ fontSize: 10.5, fontWeight: 700, color: t.textMuted, textTransform: "uppercase", letterSpacing: 0.3 }}>Maiores categorias vs. mês anterior</div>
                  {comparativoCategorias.map((c) => (
                    <div key={c.nome} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", fontSize: 11.5 }}>
                      <span style={{ fontWeight: 600 }}>{c.nome}</span>
                      <span style={{ display: "flex", alignItems: "center", gap: 6 }}>
                        <span className="mono" style={{ color: t.textMuted }}>{fmtBRL(c.atual)}</span>
                        {c.variacaoPct === null ? (
                          <span style={{ fontSize: 10, fontWeight: 600, color: t.textMuted }}>nova</span>
                        ) : (
                          <span style={{ display: "flex", alignItems: "center", gap: 2, fontSize: 10.5, fontWeight: 700, color: c.variacaoPct > 0 ? t.danger : t.primary }}>
                            {c.variacaoPct > 0 ? <TrendingUp size={11} /> : <TrendingDown size={11} />}
                            {c.variacaoPct >= 0 ? "+" : ""}{c.variacaoPct.toFixed(0)}%
                          </span>
                        )}
                      </span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </ChartCard>
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
        <div data-card="planejado" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
          <SectionTitle t={t} title="Despesas: Realizado vs Planejado" icon={SlidersHorizontal} />
          {planejadoRealizado.length === 0 ? (
            <EmptyState t={t} text="Defina valores planejados em “Planejamento” para acompanhar aqui." />
          ) : (
            <div style={{ display: "flex", flexDirection: "column", gap: 12, maxHeight: 260, overflowY: "auto" }}>
              {planejadoRealizado.map((d) => (
                <div key={d.categoria}>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}>
                    <span style={{ display: "flex", alignItems: "center", gap: 6, fontWeight: 500 }}>
                      <span style={{ width: 8, height: 8, borderRadius: 3, background: d.cor }} />
                      {d.categoria}
                    </span>
                    <span className="mono" style={{ color: t.textMuted }}>{fmtBRL(d.realizado)}{d.planejado > 0 ? ` / ${fmtBRL(d.planejado)}` : ""}</span>
                  </div>
                  <div style={{ height: 8, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden" }}>
                    <div style={{ height: "100%", width: `${Math.min(100, d.pct)}%`, background: d.pct > 100 ? t.danger : d.cor, borderRadius: 6 }} />
                  </div>
                  <div style={{ fontSize: 10.5, color: d.pct > 100 ? t.danger : t.textMuted, marginTop: 2 }}>{d.planejado > 0 ? `${d.pct}% do planejado` : "sem planejamento definido"}</div>
                </div>
              ))}
            </div>
          )}
        </div>

        <div data-card="cartoes" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
            <SectionTitle t={t} title="Cartões de Crédito" icon={CreditCard} />
            <span className="mono" style={{ fontSize: 12, color: t.textMuted }}>Total das faturas: {ocultarValores ? "••••" : fmtBRL((db.cartoes || []).filter((c) => c.status !== "inativo").reduce((s, c) => s + faturaDoCartaoNoPainel(c), 0))}</span>
          </div>
          {(db.cartoes || []).filter((c) => c.status !== "inativo").length === 0 ? (
            <EmptyState t={t} text="Nenhum cartão cadastrado ainda. Cadastre em “Cartões” no menu." />
          ) : (
            <div style={{ display: "flex", flexDirection: "column", gap: 10, maxHeight: 210, overflowY: "auto" }}>
              {(db.cartoes || []).filter((c) => c.status !== "inativo").map((c) => {
                const fat = faturaDoCartaoNoPainel(c);
                const lim = Number(c.limite) || 0;
                const pct = lim > 0 ? Math.min(100, Math.round((fat / lim) * 100)) : null;
                const venc = proximaDataDoMes(c.diaVencimento);
                return (
                  <div key={c.id} style={{ display: "flex", alignItems: "center", gap: 10 }}>
                    <div style={{ width: 28, height: 28, borderRadius: 8, overflow: "hidden", background: t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                      {c.imagem ? <img src={c.imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : <CreditCard size={13} color={t.textMuted} />}
                    </div>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 3 }}>
                        <span style={{ fontWeight: 600, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{c.nome}</span>
                        <span className="mono">{ocultarValores ? "••••" : fmtBRL(fat)}</span>
                      </div>
                      {pct != null && (
                        <div style={{ height: 5, borderRadius: 4, background: t.surfaceAlt, overflow: "hidden" }}>
                          <div style={{ height: "100%", width: `${pct}%`, background: pct >= 90 ? t.danger : t.primary, borderRadius: 4 }} />
                        </div>
                      )}
                      {venc && <div style={{ fontSize: 10, color: t.textMuted, marginTop: 2 }}>vencimento {dataBR(venc)}</div>}
                      {!c.diaFechamento && <div style={{ fontSize: 10, color: t.accent, marginTop: 2 }}>Cadastre o dia de fechamento para separar por mês</div>}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.2fr 1fr", gap: 14, marginBottom: 14 }}>
        <ChartCard t={t} cardId="pctCategoria" title="% por Categoria em relação à Receita" subtitle={MESES_LONGOS[mesSel]}>
          {percentualPorCategoria.length === 0 ? <EmptyChart t={t} /> : (
            <ResponsiveContainer width="100%" height={230}>
              <BarChart data={percentualPorCategoria}>
                <CartesianGrid stroke={t.border} vertical={false} />
                <XAxis dataKey="categoria" tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={{ stroke: t.border }} tickLine={false} interval={0} angle={-20} textAnchor="end" height={50} />
                <YAxis tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} unit="%" />
                <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => `${v}%`} />
                <Bar dataKey="pct" name="% da receita" radius={[4, 4, 0, 0]} isAnimationActive={false}>
                  {percentualPorCategoria.map((d, i) => <Cell key={i} fill={d.cor} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </ChartCard>

        <ChartCard t={t} cardId="detalhamento" title="Detalhamento de Gastos por Categoria" subtitle={MESES_LONGOS[mesSel]}>
          <select value={filtroDonut} onChange={(e) => setFiltroDonut(e.target.value)} style={{ ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12, marginBottom: 8, width: "100%" }}>
            <option value="">Todas as categorias</option>
            {categoriasDespesa.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
          </select>
          {donutData.length === 0 ? <EmptyChart t={t} /> : (
            <div style={{ position: "relative" }}>
              <ResponsiveContainer width="100%" height={200}>
                <PieChart>
                  <Pie data={donutData} dataKey="value" nameKey="name" innerRadius={50} outerRadius={78} paddingAngle={3} isAnimationActive={false}>
                    {donutData.map((entry, i) => <Cell key={i} fill={entry.color} />)}
                  </Pie>
                  <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                  <Legend wrapperStyle={{ fontSize: 11, color: t.text }} />
                </PieChart>
              </ResponsiveContainer>
              <div style={{ position: "absolute", top: "38%", left: "50%", transform: "translate(-50%,-50%)", textAlign: "center", pointerEvents: "none" }}>
                <div style={{ fontSize: 9.5, color: t.textMuted, fontWeight: 600 }}>TOTAL GASTO</div>
                <div className="mono" style={{ fontSize: 13, fontWeight: 700 }}>{fmtBRL(totalDonut)}</div>
              </div>
            </div>
          )}
        </ChartCard>
      </div>



      <div data-card="metas" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Metas Financeiras" icon={Target} />
        {metasDoPeriodo.length === 0 ? (
          <EmptyState t={t} text={(db.metas || []).filter((m) => m.status !== "inativo").length === 0 ? "Nenhuma meta cadastrada ainda." : "Nenhuma meta para o período selecionado."} />
        ) : (
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))", gap: 18 }}>
            {metasDoPeriodo.map((m) => {
              const saldo = saldoMeta(m);
              const pct = m.valorAlvo ? Math.min(100, Math.round((saldo / m.valorAlvo) * 100)) : 0;
              return (
                <div key={m.id}>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13, marginBottom: 6 }}>
                    <span style={{ fontWeight: 500 }}>{m.nome}</span>
                    <span className="mono" style={{ color: t.textMuted }}>{fmtBRL(saldo)} / {fmtBRL(m.valorAlvo)}</span>
                  </div>
                  <div style={{ height: 8, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden" }}>
                    <div style={{ height: "100%", width: `${pct}%`, background: t.primary, borderRadius: 6, transition: "width .3s" }} />
                  </div>
                  <div style={{ fontSize: 11, color: t.textMuted, marginTop: 4 }}>{pct}% concluído</div>
                </div>
              );
            })}
          </div>
        )}
      </div>
      {onVerMetas && <button onClick={onVerMetas} style={{ marginTop: 12, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600 }}>Gerenciar metas →</button>}
    </div>
  );
});

function ModalTransferencia({ t, db, onClose, onConfirmar }) {
  const [contaOrigemId, setContaOrigemId] = useState("");
  const [contaDestinoId, setContaDestinoId] = useState("");
  const [centavos, setCentavos] = useState(0);
  const [data, setData] = useState(hojeISO());

  const contasAtivas = db.contas.filter((c) => c.status === "ativo");
  const opcoesDestino = contasAtivas.filter((c) => c.id !== contaOrigemId);
  const valor = centavos / 100;
  const valido = contaOrigemId && contaDestinoId && contaOrigemId !== contaDestinoId && valor > 0;

  const confirmar = () => {
    onConfirmar({ contaOrigemId, contaDestinoId, valor, data });
  };

  return (
    <ModalShell t={t} title="Transferência entre Contas" onClose={onClose}>
      {contasAtivas.length < 2 ? (
        <EmptyState t={t} text="Você precisa de pelo menos duas contas ativas para transferir entre elas." />
      ) : (
        <>
          <Field label="Conta de origem" t={t} icon={<Wallet size={14} />}>
            <select value={contaOrigemId} onChange={(e) => { setContaOrigemId(e.target.value); if (e.target.value === contaDestinoId) setContaDestinoId(""); }} style={selectStyle(t)}>
              <option value="">Selecione…</option>
              {contasAtivas.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
            </select>
          </Field>

          <div style={{ display: "flex", justifyContent: "center", margin: "-4px 0 10px", color: t.textMuted }}>
            <ArrowLeftRight size={16} />
          </div>

          <Field label="Conta de destino" t={t} icon={<Wallet size={14} />}>
            <select value={contaDestinoId} onChange={(e) => setContaDestinoId(e.target.value)} disabled={!contaOrigemId} style={{ ...selectStyle(t), opacity: contaOrigemId ? 1 : 0.5 }}>
              <option value="">{contaOrigemId ? "Selecione…" : "Escolha a origem primeiro"}</option>
              {opcoesDestino.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
            </select>
          </Field>

          <Field label="Valor" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
            <CurrencyInput t={t} centavos={centavos} onChange={setCentavos} />
          </Field>

          <Field label="Data" t={t} icon={<Calendar size={14} />}>
            <input type="date" value={data} onChange={(e) => setData(e.target.value)} style={inputStyle(t)} />
          </Field>

          <p style={{ fontSize: 11, color: t.textMuted, margin: "-4px 0 14px" }}>
            Gera automaticamente uma despesa na conta de origem e uma receita na conta de destino, categorizadas como "Transferência entre Contas".
          </p>

          <button disabled={!valido} onClick={confirmar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}>
            <ArrowLeftRight size={15} /> Transferir {valor > 0 ? fmtBRL(valor) : ""}
          </button>
        </>
      )}
    </ModalShell>
  );
}

const thStyle = { padding: "8px 6px", borderBottom: "1px solid currentColor", fontWeight: 600, fontSize: 11.5, opacity: 0.7 };
const tdStyle = (t) => ({ padding: "9px 6px", borderBottom: `1px solid ${t.border}` });

function ChartCard({ t, title, subtitle, children, cardId }) {
  return (
    <div data-card={cardId} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, position: "relative" }}>
      <div style={{ marginBottom: 6 }}>
        <div className="display" style={{ fontSize: 14.5, fontWeight: 600 }}>{title}</div>
        <div style={{ fontSize: 12, color: t.textMuted }}>{subtitle}</div>
      </div>
      {children}
    </div>
  );
}
function EmptyChart({ t }) {
  return <div style={{ height: 230, display: "flex", alignItems: "center", justifyContent: "center", color: t.textMuted, fontSize: 12.5 }}>Sem dados para exibir</div>;
}
function EmptyOverlayNote({ t, text }) {
  return null; // overlay reservado para uso futuro quando houver dados parciais
}
function SectionTitle({ t, title, icon: Icon }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 14 }}>
      <Icon size={16} color={t.primary} />
      <span className="display" style={{ fontSize: 14.5, fontWeight: 600 }}>{title}</span>
    </div>
  );
}
function EmptyState({ t, text }) {
  return (
    <div style={{ border: `1px dashed ${t.border}`, borderRadius: 10, padding: "26px 16px", textAlign: "center", color: t.textMuted, fontSize: 12.5, lineHeight: 1.6 }}>
      {text}
    </div>
  );
}

/* ============================================================
   CATEGORIAS & SUBCATEGORIAS
   ============================================================ */
const CategoriasView = React.memo(function CategoriasView({ t, db, onChange }) {
  const [busca, setBusca] = useState("");
  const [modal, setModal] = useState(null); // { tipo: 'categoria'|'subcategoria', dado?, categoriaId? }
  const [expandida, setExpandida] = useState(null);

  const categoriasFiltradas = ordenarPorNome(db.categorias.filter((c) => c.nome.toLowerCase().includes(busca.toLowerCase())));

  const salvarCategoria = (dados) => {
    let next = { ...db };
    if (dados.id) {
      next.categorias = next.categorias.map((c) => c.id === dados.id ? { ...c, ...dados } : c);
      onChange(next, { tipoOperacao: "edição", entidade: "Categoria", entidadeId: dados.id, detalhe: dados.nome });
    } else {
      const novo = { ...dados, id: uid(), status: "ativo" };
      next.categorias = [...next.categorias, novo];
      onChange(next, { tipoOperacao: "criação", entidade: "Categoria", entidadeId: novo.id, detalhe: novo.nome });
    }
    setModal(null);
  };

  const salvarSub = (dados, categoriaId) => {
    let next = { ...db };
    if (dados.id) {
      next.subcategorias = next.subcategorias.map((s) => s.id === dados.id ? { ...s, ...dados } : s);
      onChange(next, { tipoOperacao: "edição", entidade: "Subcategoria", entidadeId: dados.id, detalhe: dados.nome });
    } else {
      const novo = { ...dados, id: uid(), categoriaId, status: "ativo" };
      next.subcategorias = [...next.subcategorias, novo];
      onChange(next, { tipoOperacao: "criação", entidade: "Subcategoria", entidadeId: novo.id, detalhe: novo.nome });
    }
    setModal(null);
  };

  const excluirLogico = (tipo, id, nome) => {
    let next = { ...db };
    if (tipo === "categoria") next.categorias = next.categorias.map((c) => c.id === id ? { ...c, status: "inativo" } : c);
    else next.subcategorias = next.subcategorias.map((s) => s.id === id ? { ...s, status: "inativo" } : s);
    onChange(next, { tipoOperacao: "exclusão", entidade: tipo === "categoria" ? "Categoria" : "Subcategoria", entidadeId: id, detalhe: `${nome} (exclusão lógica)` });
  };

  const alternarStatus = (tipo, id, nome, statusAtual) => {
    const novoStatus = statusAtual === "ativo" ? "inativo" : "ativo";
    let next = { ...db };
    if (tipo === "categoria") next.categorias = next.categorias.map((c) => c.id === id ? { ...c, status: novoStatus } : c);
    else next.subcategorias = next.subcategorias.map((s) => s.id === id ? { ...s, status: novoStatus } : s);
    onChange(next, { tipoOperacao: "edição", entidade: tipo === "categoria" ? "Categoria" : "Subcategoria", entidadeId: id, detalhe: `${nome} → ${novoStatus}` });
  };

  return (
    <div>
      <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8, border: `1px solid ${t.border}`, borderRadius: 10, padding: "8px 12px", background: t.surface, flex: "1 1 220px" }}>
          <Search size={15} color={t.textMuted} />
          <input placeholder="Buscar categoria…" value={busca} onChange={(e) => setBusca(e.target.value)} style={{ border: "none", outline: "none", background: "transparent", fontSize: 13.5, color: t.text, width: "100%" }} />
        </div>
        <button onClick={() => setModal({ tipo: "categoria" })} style={btnPrimary(t)}>
          <Plus size={15} /> Nova Categoria
        </button>
      </div>

      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
        {categoriasFiltradas.map((c) => {
          const subs = db.subcategorias.filter((s) => s.categoriaId === c.id);
          const aberto = expandida === c.id;
          return (
            <div key={c.id} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 12, boxShadow: t.shadow, opacity: c.status === "inativo" ? 0.55 : 1 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 12, padding: "13px 16px" }}>
                <button onClick={() => setExpandida(aberto ? null : c.id)} style={{ background: "none", border: "none", color: t.textMuted, display: "flex" }}>
                  {aberto ? <ChevronLeft size={15} style={{ transform: "rotate(-90deg)" }} /> : <ChevronRight size={15} />}
                </button>
                <span style={{ width: 12, height: 12, borderRadius: 4, background: c.cor, minWidth: 12 }} />
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontWeight: 600, fontSize: 13.5 }}>{c.nome}</div>
                  <div style={{ fontSize: 11.5, color: t.textMuted }}>{c.tipo} · {subs.length} subcategoria(s) · {c.status}</div>
                </div>
                <IconBtn t={t} title="Nova subcategoria" onClick={() => setModal({ tipo: "subcategoria", categoriaId: c.id })}><Plus size={14} /></IconBtn>
                <IconBtn t={t} title="Editar" onClick={() => setModal({ tipo: "categoria", dado: c })}><Pencil size={14} /></IconBtn>
                <IconBtn t={t} title={c.status === "ativo" ? "Inativar" : "Ativar"} onClick={() => alternarStatus("categoria", c.id, c.nome, c.status)}><Power size={14} /></IconBtn>
                <IconBtn t={t} title="Excluir" danger onClick={() => excluirLogico("categoria", c.id, c.nome)}><Trash2 size={14} /></IconBtn>
              </div>
              {aberto && (
                <div style={{ borderTop: `1px solid ${t.border}`, padding: "10px 16px 14px 44px", display: "flex", flexDirection: "column", gap: 8 }}>
                  {subs.length === 0 && <div style={{ fontSize: 12.5, color: t.textMuted }}>Nenhuma subcategoria cadastrada.</div>}
                  {subs.map((s) => (
                    <div key={s.id} style={{ display: "flex", alignItems: "center", gap: 10, fontSize: 13, opacity: s.status === "inativo" ? 0.55 : 1 }}>
                      <span style={{ flex: 1 }}>{s.nome} <span style={{ color: t.textMuted, fontSize: 11 }}>· {s.status}</span></span>
                      <IconBtn t={t} title="Editar" onClick={() => setModal({ tipo: "subcategoria", dado: s, categoriaId: c.id })}><Pencil size={13} /></IconBtn>
                      <IconBtn t={t} title={s.status === "ativo" ? "Inativar" : "Ativar"} onClick={() => alternarStatus("subcategoria", s.id, s.nome, s.status)}><Power size={13} /></IconBtn>
                      <IconBtn t={t} title="Excluir" danger onClick={() => excluirLogico("subcategoria", s.id, s.nome)}><Trash2 size={13} /></IconBtn>
                    </div>
                  ))}
                </div>
              )}
            </div>
          );
        })}
        {categoriasFiltradas.length === 0 && <EmptyState t={t} text="Nenhuma categoria encontrada." />}
      </div>

      {modal?.tipo === "categoria" && (
        <ModalCategoria t={t} dado={modal.dado} onClose={() => setModal(null)} onSave={salvarCategoria} />
      )}
      {modal?.tipo === "subcategoria" && (
        <ModalSubcategoria t={t} dado={modal.dado} categoria={db.categorias.find((c) => c.id === modal.categoriaId)} onClose={() => setModal(null)} onSave={(d) => salvarSub(d, modal.categoriaId)} />
      )}
    </div>
  );
});

function IconBtn({ t, children, onClick, title, danger }) {
  return (
    <button onClick={onClick} title={title} style={{ width: 28, height: 28, borderRadius: 7, border: `1px solid ${t.border}`, background: t.surfaceAlt, color: danger ? t.danger : t.text, display: "flex", alignItems: "center", justifyContent: "center" }}>
      {children}
    </button>
  );
}
const btnPrimary = (t) => ({ display: "flex", alignItems: "center", gap: 7, background: t.primary, color: t.primaryText, border: "none", borderRadius: 10, padding: "9px 16px", fontSize: 13.5, fontWeight: 600 });

function ModalShell({ t, title, onClose, children, maxWidth = 380 }) {
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(10,14,12,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 60, padding: 16 }}>
      <div className="modal-shell scrollbar" style={{ background: t.surface, borderRadius: 14, width: "100%", maxWidth, maxHeight: "90vh", overflowY: "auto", padding: 22, boxShadow: t.shadow, border: `1px solid ${t.border}` }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
          <h3 className="display" style={{ fontSize: 16, fontWeight: 600 }}>{title}</h3>
          <button onClick={onClose} style={{ background: "none", border: "none", color: t.textMuted }}><X size={18} /></button>
        </div>
        {children}
      </div>
    </div>
  );
}

const CORES = ["#2A78D6", "#EB6834", "#1BAF7A", "#B8862E", "#E87BA4", "#008300", "#4A3AA7", "#E34948"];

function ModalCategoria({ t, dado, onClose, onSave }) {
  const [nome, setNome] = useState(dado?.nome || "");
  const [tipo, setTipo] = useState(dado?.tipo || "Despesa");
  const [cor, setCor] = useState(dado?.cor || CORES[0]);

  return (
    <ModalShell t={t} title={dado ? "Editar Categoria" : "Nova Categoria"} onClose={onClose}>
      <Field label="Nome" t={t} icon={<Tags size={14} />}>
        <input value={nome} onChange={(e) => setNome(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: EDUCAÇÃO" />
      </Field>
      <div style={{ display: "flex", gap: 8, margin: "12px 0" }}>
        {["Receita", "Despesa"].map((op) => (
          <button key={op} onClick={() => setTipo(op)} style={{ flex: 1, padding: "9px 0", borderRadius: 9, border: `1px solid ${tipo === op ? t.primary : t.border}`, background: tipo === op ? `${t.primary}18` : "transparent", color: tipo === op ? t.primary : t.text, fontWeight: 600, fontSize: 13 }}>
            {op}
          </button>
        ))}
      </div>
      <div style={{ marginBottom: 18 }}>
        <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 8 }}>Cor</div>
        <div style={{ display: "flex", gap: 8 }}>
          {CORES.map((c) => (
            <button key={c} onClick={() => setCor(c)} style={{ width: 26, height: 26, borderRadius: "50%", background: c, border: cor === c ? `2px solid ${t.text}` : "2px solid transparent" }} />
          ))}
        </div>
      </div>
      <button disabled={!nome.trim()} onClick={() => onSave({ id: dado?.id, nome: nome.trim(), tipo, cor })} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: nome.trim() ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
    </ModalShell>
  );
}

function ModalSubcategoria({ t, dado, categoria, onClose, onSave }) {
  const [nome, setNome] = useState(dado?.nome || "");
  return (
    <ModalShell t={t} title={dado ? "Editar Subcategoria" : `Nova Subcategoria em "${categoria?.nome}"`} onClose={onClose}>
      <Field label="Nome" t={t} icon={<Tags size={14} />}>
        <input value={nome} onChange={(e) => setNome(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: MATERIAL ESCOLAR" />
      </Field>
      <button disabled={!nome.trim()} onClick={() => onSave({ id: dado?.id, nome: nome.trim() })} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8, opacity: nome.trim() ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
    </ModalShell>
  );
}

/* ============================================================
   CONTAS
   ============================================================ */
const TIPOS_CONTA = ["Corrente", "Poupança", "Investimento", "Caixinhas"];

function fileToCompressedDataURL(file, maxSize = 96) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Falha ao ler a imagem"));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error("Arquivo inválido"));
      img.onload = () => {
        const scale = Math.min(1, maxSize / Math.max(img.width, img.height));
        const w = Math.max(1, Math.round(img.width * scale));
        const h = Math.max(1, Math.round(img.height * scale));
        const canvas = document.createElement("canvas");
        canvas.width = w; canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL("image/png", 0.85));
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

/* Foto de veículo: aparece INTEIRA (sem corte) no formato do card, sobre um fundo desfocado da própria foto. */
function fileToFitDataURL(file, w = 800, h = 450) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Falha ao ler a imagem"));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error("Arquivo inválido"));
      img.onload = () => {
        const canvas = document.createElement("canvas");
        canvas.width = w; canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.fillStyle = "#ffffff"; ctx.fillRect(0, 0, w, h);
        const cobre = Math.max(w / img.width, h / img.height);
        const cabe = Math.min(w / img.width, h / img.height);
        if (Math.abs(cobre - cabe) > 0.02) { // só precisa de fundo se a proporção for diferente
          try { ctx.filter = "blur(22px)"; } catch (e) { /* sem suporte: fica o fundo branco */ }
          const bw = img.width * cobre, bh = img.height * cobre;
          ctx.drawImage(img, (w - bw) / 2, (h - bh) / 2, bw, bh);
          try { ctx.filter = "none"; } catch (e) { /* ignore */ }
          ctx.fillStyle = "rgba(255,255,255,0.35)"; ctx.fillRect(0, 0, w, h);
        }
        const fw = img.width * cabe, fh = img.height * cabe;
        ctx.drawImage(img, (w - fw) / 2, (h - fh) / 2, fw, fh);
        resolve(canvas.toDataURL("image/jpeg", 0.85));
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

/* Capa em formato fixo (recorte central, "cover") salva em JPEG — leve e idêntica ao que a tela mostra. */
function fileToCoverDataURL(file, w = 900, h = 300) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Falha ao ler a imagem"));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error("Arquivo inválido"));
      img.onload = () => {
        const escala = Math.max(w / img.width, h / img.height);
        const sw = w / escala, sh = h / escala;
        const canvas = document.createElement("canvas");
        canvas.width = w; canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.fillStyle = "#ffffff"; ctx.fillRect(0, 0, w, h);
        ctx.drawImage(img, (img.width - sw) / 2, (img.height - sh) / 2, sw, sh, 0, 0, w, h);
        resolve(canvas.toDataURL("image/jpeg", 0.82));
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

const ContasView = React.memo(function ContasView({ t, db, onChange }) {
  const [modal, setModal] = useState(null); // { dado? }
  const [extratoContaId, setExtratoContaId] = useState(null);

  const salvar = (dados) => {
    let next = { ...db };
    if (dados.id) {
      next.contas = next.contas.map((c) => c.id === dados.id ? { ...c, ...dados } : c);
      onChange(next, { tipoOperacao: "edição", entidade: "Conta", entidadeId: dados.id, detalhe: dados.nomeConta });
    } else {
      const novo = { ...dados, id: uid(), status: "ativo" };
      next.contas = [...next.contas, novo];
      onChange(next, { tipoOperacao: "criação", entidade: "Conta", entidadeId: novo.id, detalhe: novo.nomeConta });
    }
    setModal(null);
  };

  const alternarStatus = (conta) => {
    const novoStatus = conta.status === "ativo" ? "inativo" : "ativo";
    const next = { ...db, contas: db.contas.map((c) => c.id === conta.id ? { ...c, status: novoStatus } : c) };
    onChange(next, { tipoOperacao: "edição", entidade: "Conta", entidadeId: conta.id, detalhe: `${conta.nomeConta} → ${novoStatus}` });
  };

  const saldoAtivo = db.contas.filter((c) => c.status === "ativo").reduce((s, c) => s + saldoConta(c, db.transacoes), 0);

  return (
    <div>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16, flexWrap: "wrap", gap: 10 }}>
        <div>
          <div style={{ fontSize: 12.5, color: t.textMuted }}>Saldo total das contas ativas</div>
          <div className="mono" style={{ fontSize: 22, fontWeight: 600 }}>{fmtBRL(saldoAtivo)}</div>
        </div>
        <button onClick={() => setModal({})} style={btnPrimary(t)}>
          <Plus size={15} /> Nova Conta
        </button>
      </div>

      {db.contas.length === 0 ? (
        <EmptyState t={t} text="Nenhuma conta cadastrada ainda. Clique em “Nova Conta” para começar." />
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(240px, 1fr))", gap: 14 }}>
          {db.contas.map((c) => (
            <div key={c.id} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 16, boxShadow: t.shadow, opacity: c.status === "inativo" ? 0.55 : 1 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
                <div style={{ width: 38, height: 38, borderRadius: 10, overflow: "hidden", background: t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, border: `1px solid ${t.border}` }}>
                  {c.imagem ? <img src={c.imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : <Landmark size={16} color={t.textMuted} />}
                </div>
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 600, fontSize: 13.5, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{c.nomeConta}</div>
                  <div style={{ fontSize: 11.5, color: t.textMuted }}>{c.tipoConta} · {c.status}</div>
                </div>
              </div>
              <div className="mono" style={{ fontSize: 19, fontWeight: 600, marginBottom: 14 }}>{fmtBRL(saldoConta(c, db.transacoes))}</div>
              <div style={{ display: "flex", gap: 8 }}>
                <button onClick={() => setModal({ dado: c })} style={{ ...btnGhost(t), flex: 1 }}><Pencil size={13} /> Editar</button>
                <button onClick={() => alternarStatus(c)} style={{ ...btnGhost(t), flex: 1 }}><Power size={13} /> {c.status === "ativo" ? "Inativar" : "Ativar"}</button>
              </div>
              <button onClick={() => setExtratoContaId(c.id)} style={{ ...btnGhost(t), width: "100%", marginTop: 8 }}><Receipt size={13} /> Extrato</button>
            </div>
          ))}
        </div>
      )}
      {modal && <ModalConta t={t} dado={modal.dado} onClose={() => setModal(null)} onSave={salvar} />}
      {extratoContaId && <ModalExtrato t={t} db={db} conta={db.contas.find((c) => c.id === extratoContaId)} onClose={() => setExtratoContaId(null)} />}
    </div>
  );
});


const btnGhost = (t) => ({ display: "flex", alignItems: "center", justifyContent: "center", gap: 6, border: `1px solid ${t.border}`, background: t.surfaceAlt, color: t.text, borderRadius: 9, padding: "8px 10px", fontSize: 12.5, fontWeight: 500 });

function primeiroDiaMesAtualISO() {
  const h = new Date();
  return `${h.getFullYear()}-${String(h.getMonth() + 1).padStart(2, "0")}-01`;
}
function ultimoDiaMesAtualISO() {
  const h = new Date();
  const u = new Date(h.getFullYear(), h.getMonth() + 1, 0);
  return `${u.getFullYear()}-${String(u.getMonth() + 1).padStart(2, "0")}-${String(u.getDate()).padStart(2, "0")}`;
}
// Último/primeiro dia do mês de uma data ISO ("YYYY-MM-DD") — usados para manter os filtros de período "de/até"
// sempre com um intervalo válido, mesmo quando o usuário troca só o mês/ano de uma das pontas do período
// (ex.: "até" ficou em 31 mas o mês novo não tem dia 31, ou o "de" avançou para depois do "até").
function fimDoMesISO(anoMesDiaISO) {
  const [ano, mes] = anoMesDiaISO.split("-").map(Number);
  const ultimo = new Date(ano, mes, 0).getDate();
  return `${ano}-${String(mes).padStart(2, "0")}-${String(ultimo).padStart(2, "0")}`;
}
function inicioDoMesISO(anoMesDiaISO) {
  const [ano, mes] = anoMesDiaISO.split("-").map(Number);
  return `${ano}-${String(mes).padStart(2, "0")}-01`;
}

/* Campo de data para filtros de período.
   O <input type="date"> do navegador emite valores PARCIAIS enquanto se digita (ex.: ano "0002", "0226") ou vazio.
   Aqui o rascunho fica local e só vai para o app quando a data está completa e plausível — assim a outra data do
   período nunca é "corrigida" no meio da digitação. O ajuste do período invertido acontece ao sair do campo. */
const dataISOValida = (v) => /^\d{4}-\d{2}-\d{2}$/.test(v || "") && Number(v.slice(0, 4)) >= 1900 && Number(v.slice(0, 4)) <= 2100;
function InputData({ value, onCommit, onBlurAjuste, permitirVazio = false, style, ...rest }) {
  const [rascunho, setRascunho] = useState(value || "");
  useEffect(() => { setRascunho(value || ""); }, [value]);
  return (
    <input
      type="date" value={rascunho} style={style} {...rest}
      onChange={(e) => {
        const v = e.target.value;
        setRascunho(v);
        if (v === "") { if (permitirVazio) onCommit(""); return; }
        if (dataISOValida(v)) onCommit(v);
      }}
      onBlur={() => {
        if (rascunho !== "" && !dataISOValida(rascunho)) setRascunho(value || ""); // descarta data incompleta/absurda
        if (onBlurAjuste) onBlurAjuste();
      }}
    />
  );
}

function ModalExtrato({ t, db, conta, onClose }) {
  const [dataIni, setDataIni] = useState(primeiroDiaMesAtualISO());
  const [dataFim, setDataFim] = useState(ultimoDiaMesAtualISO());
  // Mantém o período sempre válido: se o "de" avançar para depois do "até" (ex.: trocou o mês do início
  // e o fim ficou para trás), empurra o "até" para o fim do mês do "de" — e vice-versa — em vez de deixar
  // o intervalo invertido/vazio silenciosamente.
  if (!conta) return null;
  const movimentosMap = new Map();
  (db.transacoes || []).forEach((tx) => {
    const pertence = (tx.origemTipo === "conta" && tx.origemId === conta.id) || (tx.contaPagamentoId === conta.id && tx.origemTipo !== "cartao");
    if (pertence) movimentosMap.set(tx.id, tx);
  });
  const movimentos = Array.from(movimentosMap.values())
    .filter((tx) => { const ref = tx.dataBaixa || tx.data; return !dataIni || (ref && ref >= dataIni); })
    .filter((tx) => { const ref = tx.dataBaixa || tx.data; return !dataFim || (ref && ref <= dataFim); })
    .sort((a, b) => (b.data || "").localeCompare(a.data || "") || (b.dataBaixa || "").localeCompare(a.dataBaixa || ""));
  const totalPeriodo = movimentos.filter((tx) => tx.status !== "cancelado").reduce((s, tx) => s + (tx.tipo === "Receita" ? (Number(tx.valor) || 0) : -(Number(tx.valor) || 0)), 0);

  return (
    <ModalShell t={t} title={`Extrato — ${conta.nomeConta}`} onClose={onClose}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: t.surfaceAlt, borderRadius: 10, padding: "10px 14px", marginBottom: 12 }}>
        <span style={{ fontSize: 12.5, color: t.textMuted }}>Saldo atual</span>
        <span className="mono" style={{ fontSize: 16, fontWeight: 700 }}>{fmtBRL(saldoConta(conta, db.transacoes))}</span>
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap", marginBottom: 6 }}>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11.5, color: t.textMuted, fontWeight: 600 }}><Calendar size={12} /> Período:</span>
        <InputData value={dataIni} onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIni || "").slice(0, 7)) setDataFim(fimDoMesISO(v)); setDataIni(v); }} onBlurAjuste={() => { if (dataIni && dataFim && dataIni > dataFim) setDataFim(fimDoMesISO(dataIni)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 7px", fontSize: 12, width: "auto", minWidth: 130, flexShrink: 0 }} />
        <span style={{ fontSize: 11.5, color: t.textMuted }}>até</span>
        <InputData value={dataFim} onCommit={setDataFim} onBlurAjuste={() => { if (dataIni && dataFim && dataFim < dataIni) setDataIni(inicioDoMesISO(dataFim)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 7px", fontSize: 12, width: "auto", minWidth: 130, flexShrink: 0 }} />
      </div>
      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11.5, color: t.textMuted, marginBottom: 12 }}>
        <span>{movimentos.length} lançamento(s) no período</span>
        <span className="mono">Resultado: <strong style={{ color: totalPeriodo >= 0 ? t.primary : t.danger }}>{fmtBRL(totalPeriodo)}</strong></span>
      </div>

      {movimentos.length === 0 ? (
        <EmptyState t={t} text="Nenhuma movimentação encontrada nesta conta ainda." />
      ) : (
        <div style={{ display: "flex", flexDirection: "column", maxHeight: 420, overflowY: "auto" }}>
          {movimentos.map((tx) => {
            const viaCartao = tx.origemTipo === "cartao";
            return (
              <div key={tx.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "10px 0", borderBottom: `1px solid ${t.border}`, gap: 10, opacity: tx.status === "cancelado" ? 0.5 : 1 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 9, minWidth: 0 }}>
                  <div style={{ width: 28, height: 28, borderRadius: 8, background: tx.tipo === "Receita" ? `${t.primary}18` : `${t.danger}18`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                    {tx.tipo === "Receita" ? <ArrowUpCircle size={13} color={t.primary} /> : <ArrowDownCircle size={13} color={t.danger} />}
                  </div>
                  <div style={{ minWidth: 0 }}>
                    <div style={{ fontSize: 12.5, fontWeight: 500, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", maxWidth: 220 }}>{tx.descricao}</div>
                    <div style={{ fontSize: 10.5, color: t.textMuted }}>
                      {dataBR(tx.dataBaixa || tx.data)}{viaCartao ? " · pagamento de fatura" : ""}
                      {Number(tx.estornoValor) > 0 && <span title={tx.estornoDescricao || undefined} style={{ marginLeft: 6, fontWeight: 700, color: "#1BAF7A", background: "#1BAF7A1A", padding: "1px 6px", borderRadius: 5, whiteSpace: "nowrap" }}>ESTORNO DE {fmtBRL(tx.estornoValor)}</span>}
                    </div>
                    {Number(tx.estornoValor) > 0 && tx.estornoDescricao && <div style={{ fontSize: 10.5, color: t.textMuted, fontStyle: "italic", maxWidth: 240, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{tx.estornoDescricao}</div>}
                  </div>
                </div>
                <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 3 }}>
                  <span className="mono" style={{ fontSize: 13, fontWeight: 600, color: tx.tipo === "Receita" ? t.primary : t.danger }}>
                    {tx.tipo === "Receita" ? "+" : "−"} {fmtBRL(tx.valor)}
                  </span>
                  <StatusTag t={t} status={tx.status} tipo={tx.tipo} />
                </div>
              </div>
            );
          })}
        </div>
      )}
    </ModalShell>
  );
}

function ModalCartao({ t, db, dado, onClose, onSave }) {
  const [nome, setNome] = useState(dado?.nome || "");
  const [centavosLimite, setCentavosLimite] = useState(Math.round((Number(dado?.limite) || 0) * 100));
  const [diaFechamento, setDiaFechamento] = useState(dado?.diaFechamento || "");
  const [diaVencimento, setDiaVencimento] = useState(dado?.diaVencimento || "");
  const [contaPadraoId, setContaPadraoId] = useState(dado?.contaPadraoId || "");
  const [imagem, setImagem] = useState(dado?.imagem || null);
  const [erroImg, setErroImg] = useState("");

  const contasAtivas = (db?.contas || []).filter((c) => c.status === "ativo");

  const escolherImagem = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErroImg("");
    if (!file.type.startsWith("image/")) { setErroImg("Selecione um arquivo de imagem."); return; }
    try {
      const dataUrl = await fileToCompressedDataURL(file, 96);
      setImagem(dataUrl);
    } catch (err) {
      setErroImg("Não foi possível carregar essa imagem.");
    }
  };

  const salvar = () => {
    onSave({
      id: dado?.id, nome: nome.trim(), limite: centavosLimite / 100, imagem,
      diaFechamento: diaFechamento ? Number(diaFechamento) : null,
      diaVencimento: diaVencimento ? Number(diaVencimento) : null,
      contaPadraoId: contaPadraoId || null
    });
  };

  return (
    <ModalShell t={t} title={dado ? "Editar Cartão" : "Novo Cartão"} onClose={onClose}>
      <div style={{ display: "flex", justifyContent: "center", marginBottom: 16 }}>
        <label style={{ position: "relative", cursor: "pointer" }}>
          <div style={{ width: 64, height: 64, borderRadius: 16, overflow: "hidden", background: t.surfaceAlt, border: `1.5px dashed ${t.border}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
            {imagem ? <img src={imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : <CreditCard size={22} color={t.textMuted} />}
          </div>
          <div style={{ position: "absolute", bottom: -4, right: -4, width: 22, height: 22, borderRadius: "50%", background: t.primary, color: t.primaryText, display: "flex", alignItems: "center", justifyContent: "center", border: `2px solid ${t.surface}` }}>
            <Plus size={12} />
          </div>
          <input type="file" accept="image/*" onChange={escolherImagem} style={{ display: "none" }} />
        </label>
      </div>
      {erroImg && <div style={{ color: t.danger, fontSize: 12, textAlign: "center", marginBottom: 10 }}>{erroImg}</div>}

      <Field label="Nome do cartão" t={t} icon={<CreditCard size={14} />}>
        <input value={nome} onChange={(e) => setNome(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: NUBANK, INTER, MERCADO PAGO…" />
      </Field>
      <Field label="Limite (opcional)" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
        <CurrencyInput t={t} centavos={centavosLimite} onChange={setCentavosLimite} />
      </Field>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
        <Field label="Dia do fechamento" t={t} icon={<CalendarClock size={14} />}>
          <input type="number" min="1" max="31" value={diaFechamento} onChange={(e) => setDiaFechamento(e.target.value)} style={inputStyle(t)} placeholder="Ex: 20" />
        </Field>
        <Field label="Dia do vencimento" t={t} icon={<Calendar size={14} />}>
          <input type="number" min="1" max="31" value={diaVencimento} onChange={(e) => setDiaVencimento(e.target.value)} style={inputStyle(t)} placeholder="Ex: 27" />
        </Field>
      </div>

      <Field label="Conta padrão para pagamento (opcional)" t={t} icon={<Wallet size={14} />}>
        <select value={contaPadraoId} onChange={(e) => setContaPadraoId(e.target.value)} style={selectStyle(t)}>
          <option value="">Nenhuma</option>
          {contasAtivas.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
        </select>
      </Field>
      <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px" }}>Usada como sugestão automática na hora de pagar a fatura.</p>

      <button disabled={!nome.trim()} onClick={salvar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8, opacity: nome.trim() ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
      {dado && <p style={{ fontSize: 11, color: t.textMuted, textAlign: "center", marginTop: 10 }}>Cartões não podem ser excluídos — apenas editados ou inativados.</p>}
    </ModalShell>
  );
}

function ModalConta({ t, dado, onClose, onSave }) {
  const [nomeConta, setNomeConta] = useState(dado?.nomeConta || "");
  const [tipoConta, setTipoConta] = useState(dado?.tipoConta || TIPOS_CONTA[0]);
  const [centavosSaldo, setCentavosSaldo] = useState(Math.round((Number(dado?.saldoAtual) || 0) * 100));
  const [imagem, setImagem] = useState(dado?.imagem || null);
  const [erroImg, setErroImg] = useState("");

  const escolherImagem = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErroImg("");
    if (!file.type.startsWith("image/")) { setErroImg("Selecione um arquivo de imagem."); return; }
    try {
      const dataUrl = await fileToCompressedDataURL(file, 96);
      setImagem(dataUrl);
    } catch (err) {
      setErroImg("Não foi possível carregar essa imagem.");
    }
  };

  const salvar = () => {
    onSave({
      id: dado?.id,
      nomeConta: nomeConta.trim(),
      tipoConta,
      saldoAtual: centavosSaldo / 100,
      imagem
    });
  };

  return (
    <ModalShell t={t} title={dado ? "Editar Conta" : "Nova Conta"} onClose={onClose}>
      <div style={{ display: "flex", justifyContent: "center", marginBottom: 16 }}>
        <label style={{ position: "relative", cursor: "pointer" }}>
          <div style={{ width: 64, height: 64, borderRadius: 16, overflow: "hidden", background: t.surfaceAlt, border: `1.5px dashed ${t.border}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
            {imagem ? <img src={imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : <Landmark size={22} color={t.textMuted} />}
          </div>
          <div style={{ position: "absolute", bottom: -4, right: -4, width: 22, height: 22, borderRadius: "50%", background: t.primary, color: t.primaryText, display: "flex", alignItems: "center", justifyContent: "center", border: `2px solid ${t.surface}` }}>
            <Plus size={12} />
          </div>
          <input type="file" accept="image/*" onChange={escolherImagem} style={{ display: "none" }} />
        </label>
      </div>
      {erroImg && <div style={{ color: t.danger, fontSize: 12, textAlign: "center", marginBottom: 10 }}>{erroImg}</div>}
      {imagem && (
        <div style={{ textAlign: "center", marginBottom: 12 }}>
          <button onClick={() => setImagem(null)} style={{ background: "none", border: "none", color: t.textMuted, fontSize: 11.5 }}>Remover imagem</button>
        </div>
      )}

      <Field label="Nome da conta" t={t} icon={<Wallet size={14} />}>
        <input value={nomeConta} onChange={(e) => setNomeConta(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: NUBANK, RESERVA, CAIXINHA VIAGEM…" />
      </Field>

      <div style={{ margin: "12px 0" }}>
        <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 8 }}>Tipo de conta</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
          {TIPOS_CONTA.map((op) => (
            <button key={op} onClick={() => setTipoConta(op)} style={{ padding: "9px 0", borderRadius: 9, border: `1px solid ${tipoConta === op ? t.primary : t.border}`, background: tipoConta === op ? `${t.primary}18` : "transparent", color: tipoConta === op ? t.primary : t.text, fontWeight: 600, fontSize: 12.5 }}>
              {op}
            </button>
          ))}
        </div>
      </div>

      <Field label="Saldo inicial" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
        <CurrencyInput t={t} centavos={centavosSaldo} onChange={setCentavosSaldo} />
      </Field>
      <p style={{ fontSize: 11, color: t.textMuted, margin: "-4px 0 14px" }}>
        Valor que a conta já tinha antes de começar a usar o sistema. A partir daqui, o saldo é atualizado automaticamente conforme você dá baixa em receitas e despesas.
      </p>

      <button disabled={!nomeConta.trim()} onClick={salvar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8, opacity: nomeConta.trim() ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
      {dado && <p style={{ fontSize: 11, color: t.textMuted, textAlign: "center", marginTop: 10 }}>Contas não podem ser excluídas — apenas editadas ou inativadas, preservando o histórico.</p>}
    </ModalShell>
  );
}

/* ============================================================
   TRANSAÇÕES
   ============================================================ */
function addMonthsISO(dateStr, n) {
  const [y, m, d] = dateStr.split("-").map(Number);
  // dia 29/30/31 em mês mais curto cai no último dia do mês (31/01 + 1 mês = 28/02, e não 03/03)
  const ultimoDia = new Date(y, (m - 1) + n + 1, 0).getDate();
  const dt = new Date(y, (m - 1) + n, Math.min(d, ultimoDia));
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(dt.getDate()).padStart(2, "0")}`;
}
function addDaysISO(dateStr, n) {
  const [y, m, d] = dateStr.split("-").map(Number);
  const dt = new Date(y, m - 1, d + n);
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(dt.getDate()).padStart(2, "0")}`;
}
function addPeriodoISO(dateStr, i, freq) {
  if (!dateStr) return dateStr;
  if (freq === "Semanal") return addDaysISO(dateStr, 7 * i);
  if (freq === "Quinzenal") return addDaysISO(dateStr, 14 * i);
  if (freq === "Anual") return addMonthsISO(dateStr, 12 * i);
  if (freq === "Mensal") return addMonthsISO(dateStr, i);
  return dateStr; // Única
}
/* Data de hoje no horário LOCAL (Brasília) — toISOString() usa UTC e virava o dia seguinte depois das 21h */
const hojeISO = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`; };
/* Data padrão do registro de saldo de ativos: último dia do mês (horário local).
   Nos 5 primeiros dias do mês sugere o último dia do mês anterior (atualização feita com atraso). */
const fimMesReferenciaISO = () => {
  const h = new Date();
  const u = h.getDate() <= 5 ? new Date(h.getFullYear(), h.getMonth(), 0) : new Date(h.getFullYear(), h.getMonth() + 1, 0);
  return `${u.getFullYear()}-${String(u.getMonth() + 1).padStart(2, "0")}-${String(u.getDate()).padStart(2, "0")}`;
};
const dataBR = (iso) => iso ? iso.split("-").reverse().join("/") : "—";
const FREQUENCIAS = ["Única", "Semanal", "Quinzenal", "Mensal", "Anual"];

function origemNome(db, tx) {
  if (tx.origemTipo === "cartao") { const c = (db.cartoes || []).find((x) => x.id === tx.origemId); return c ? c.nome : "Cartão removido"; }
  const c = db.contas.find((x) => x.id === tx.origemId); return c ? c.nomeConta : "Conta removida";
}
function cartaoNome(db, tx) {
  if (tx.origemTipo !== "cartao") return null;
  const c = (db.cartoes || []).find((x) => x.id === tx.origemId);
  return c ? c.nome : "Cartão removido";
}
function categoriaNome(db, tx) {
  const cat = tx.categoriaId ? db.categorias.find((c) => c.id === tx.categoriaId) : null;
  return cat ? cat.nome : null;
}
function subcategoriaNome(db, tx) {
  const sub = tx.subcategoriaId ? db.subcategorias.find((s) => s.id === tx.subcategoriaId) : null;
  return sub ? sub.nome : null;
}

/* Campo de valor com máscara automática de milhar/centavos (estilo apps bancários BR) */
function CurrencyInput({ centavos, onChange, t, placeholder }) {
  const display = ((Number(centavos) || 0) / 100).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const handle = (e) => {
    const digits = e.target.value.replace(/\D/g, "").replace(/^0+(?=\d)/, "");
    onChange(digits === "" ? 0 : parseInt(digits, 10));
  };
  return <input inputMode="numeric" value={display} onChange={handle} style={inputStyle(t)} placeholder={placeholder} />;
}

const TransacoesView = React.memo(function TransacoesView({ t, db, onChange, intent, onConsumeIntent }) {
  const [modal, setModal] = useState(null); // {} novo | {dado} editar
  const [modalBaixa, setModalBaixa] = useState(null);
  const [excluindoTx, setExcluindoTx] = useState(null); // transação aguardando confirmação de exclusão
  const [acaoGrupo, setAcaoGrupo] = useState(null); // { acao: "cancelar" | "excluir", tx } — pergunta para as outras parcelas
  const [selIds, setSelIds] = useState(() => new Set()); // linhas marcadas para apagar em lote
  const [excluindoVarias, setExcluindoVarias] = useState(false);
  const [filtro, setFiltro] = useState("todas"); // todas | Receita | Despesa
  const [filtroStatus, setFiltroStatus] = useState("todos"); // todos | pendente | concluido | cancelado
  const [qtdVisivel, setQtdVisivel] = useState(40);
  const [filtroCategoria, setFiltroCategoria] = useState(""); // "" = todas
  const [filtroSubcategoria, setFiltroSubcategoria] = useState(""); // "" = todas
  const [filtroCartao, setFiltroCartao] = useState(""); // "" = todos os cartões
  const [dataIni, setDataIni] = useState(primeiroDiaMesAtualISO());
  const [dataFim, setDataFim] = useState(ultimoDiaMesAtualISO());
  // Mantém o período sempre válido: se o "de" avançar para depois do "até" (ex.: trocou o mês do início
  // e o fim ficou para trás), empurra o "até" para o fim do mês do "de" — e vice-versa — em vez de deixar
  // o intervalo invertido/vazio silenciosamente.
  const [busca, setBusca] = useState("");
  const [sortCol, setSortCol] = useState("data"); // data | descricao | origem | cartao | valor | status
  const [sortDir, setSortDir] = useState("desc"); // asc | desc

  const alternarOrdenacao = (coluna) => {
    if (sortCol === coluna) {
      setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    } else {
      setSortCol(coluna);
      setSortDir(coluna === "data" || coluna === "valor" ? "desc" : "asc");
    }
  };

  useEffect(() => {
    if (intent) {
      setModal({ tipoInicial: intent });
      setFiltro(intent);
      if (onConsumeIntent) onConsumeIntent();
    }
  }, [intent]);

  useEffect(() => {
    setQtdVisivel(40);
  }, [filtro, filtroStatus, filtroCategoria, filtroSubcategoria, filtroCartao, dataIni, dataFim, busca]);

  const criarSubcategoriaRapida = (categoriaId, nome) => {
    const nova = { id: uid(), categoriaId, nome: nome.trim(), status: "ativo" };
    const next = { ...db, subcategorias: [...db.subcategorias, nova] };
    onChange(next, { tipoOperacao: "criação", entidade: "Subcategoria", entidadeId: nova.id, detalhe: nome.trim() });
    return nova.id;
  };

  /* Ao editar uma parcela (despesa parcelada ou receita recorrente) trocando conta/cartão, categoria ou subcategoria,
     pergunta se a mudança vale também para as outras parcelas do mesmo lançamento (mesmo grupoParcelamento). */
  const [perguntaParcelas, setPerguntaParcelas] = useState(null); // { form, tx, grupo, mudouOrigem, mudouClassif }
  const parcelasDoGrupo = (tx) => !tx?.grupoParcelamento ? [] : db.transacoes
    .filter((x) => x.grupoParcelamento === tx.grupoParcelamento)
    .sort((a, b) => ((a.parcelaAtual || a.ocorrenciaAtual || 0) - (b.parcelaAtual || b.ocorrenciaAtual || 0)) || (a.data || "").localeCompare(b.data || ""));

  const aplicarEdicao = (form, escopo) => {
    // escopo: "esta" | "proximas" | "todas"
    const txOriginal = db.transacoes.find((x) => x.id === form.id);
    const grupo = parcelasDoGrupo(txOriginal);
    const idxAtual = grupo.findIndex((x) => x.id === form.id);
    const mudouOrigem = txOriginal && (txOriginal.origemTipo !== form.origemTipo || txOriginal.origemId !== form.origemId);
    const mudouClassifA = txOriginal && ((txOriginal.categoriaId || null) !== (form.categoriaId || null) || (txOriginal.subcategoriaId || null) !== (form.subcategoriaId || null));
    const mudouDescA = txOriginal && semAcento(baseDescricaoTx(txOriginal.descricao)) !== semAcento(baseDescricaoTx(form.descricao)) && baseDescricaoTx(form.descricao).trim() !== "";
    const mudouValorA = txOriginal && Math.round((Number(txOriginal.valor) || 0) * 100) !== Math.round((Number(form.valor) || 0) * 100);
    const alvos = new Set(escopo === "todas" ? grupo.map((x) => x.id) : escopo === "proximas" ? grupo.slice(idxAtual).map((x) => x.id) : []);
    alvos.delete(form.id);
    let origemPulada = 0, valorPulado = 0;
    const next = { ...db };
    next.transacoes = next.transacoes.map((tx) => {
      if (tx.id === form.id) return {
        ...tx, tipo: form.tipo, descricao: form.descricao, valor: form.valor, multaJuros: form.multaJuros, data: form.data,
        origemTipo: form.origemTipo, origemId: form.origemId,
        categoriaId: form.categoriaId, subcategoriaId: form.subcategoriaId,
        dataInclusao: form.dataInclusao, dataRecebimento: form.dataRecebimento,
        status: form.statusInicial || tx.status, dataBaixa: form.dataBaixa, contaPagamentoId: form.contaPagamentoId
      };
      if (!alvos.has(tx.id)) return tx;
      const atualizada = { ...tx };
      if (mudouClassifA) { atualizada.categoriaId = form.categoriaId; atualizada.subcategoriaId = form.subcategoriaId; }
      if (mudouDescA) {
        // troca só o nome; o "(n/N)" de cada parcela é preservado
        const novaBase = baseDescricaoTx(form.descricao).trim();
        const suf = String(tx.descricao || "").match(/\s*\(\d+\/\d+\)\s*$/);
        atualizada.descricao = suf ? `${novaBase} ${suf[0].trim()}` : novaBase;
      }
      if (mudouValorA) {
        // parcelas já pagas/recebidas mantêm o valor, para não distorcer saldo e fatura fechada
        if (tx.status === "pendente") atualizada.valor = form.valor; else valorPulado++;
      }
      // Conta/cartão não muda em parcelas já pagas/recebidas nem canceladas — mexeria no saldo e na fatura já quitada
      if (mudouOrigem) {
        if (tx.status === "pendente") { atualizada.origemTipo = form.origemTipo; atualizada.origemId = form.origemId; }
        else origemPulada++;
      }
      return atualizada;
    });
    const qtdOutras = alvos.size;
    onChange(next, { tipoOperacao: "edição", entidade: "Transação", entidadeId: form.id, detalhe: `${form.descricao}${qtdOutras ? ` (+ ${qtdOutras} parcela(s) do mesmo lançamento${origemPulada ? `; conta mantida em ${origemPulada} já quitada(s)` : ""})` : ""}` });
    setPerguntaParcelas(null);
    setModal(null);
  };

  const salvar = (form) => {
    let next = { ...db };
    if (form.id) {
      const txOriginal = db.transacoes.find((x) => x.id === form.id);
      const grupo = parcelasDoGrupo(txOriginal);
      const mudouOrigem = txOriginal && (txOriginal.origemTipo !== form.origemTipo || txOriginal.origemId !== form.origemId);
      const mudouClassif = txOriginal && ((txOriginal.categoriaId || null) !== (form.categoriaId || null) || (txOriginal.subcategoriaId || null) !== (form.subcategoriaId || null));
      const mudouDescricao = txOriginal && semAcento(baseDescricaoTx(txOriginal.descricao)) !== semAcento(baseDescricaoTx(form.descricao)) && baseDescricaoTx(form.descricao).trim() !== "";
      const mudouValor = txOriginal && Math.round((Number(txOriginal.valor) || 0) * 100) !== Math.round((Number(form.valor) || 0) * 100);
      if (grupo.length > 1 && (mudouOrigem || mudouClassif || mudouDescricao || mudouValor)) {
        setPerguntaParcelas({ form, tx: txOriginal, grupo, mudouOrigem, mudouClassif, mudouDescricao, mudouValor });
        return;
      }
      aplicarEdicao(form, "esta");
      return;
    } else if (form.tipo === "Despesa" && form.modoDespesa === "fixa") {
      const { grupoId, meses, transacoes: novasFixas } = gerarDespesaFixa(form);
      next.transacoes = [...next.transacoes, ...novasFixas];
      onChange(next, { tipoOperacao: "criação", entidade: "Transação", entidadeId: grupoId, detalhe: `${form.descricao} (despesa fixa: ${meses}x de ${fmtBRL(form.valor)})` });
    } else if (form.tipo === "Despesa") {
      const parcelas = Math.max(1, Number(form.parcelas) || 1);
      const grupoId = uid();
      const valorParcela = Math.round((Number(form.valor) / parcelas) * 100) / 100;
      let acumulado = 0;
      const novas = Array.from({ length: parcelas }, (_, i) => {
        const valor = i === parcelas - 1 ? Math.round((Number(form.valor) - acumulado) * 100) / 100 : valorParcela;
        acumulado += valorParcela;
        return {
          id: uid(), tipo: "Despesa",
          descricao: parcelas > 1 ? `${form.descricao} (${i + 1}/${parcelas})` : form.descricao,
          valor, data: addMonthsISO(form.data, i),
          origemTipo: form.origemTipo, origemId: form.origemId,
          categoriaId: form.categoriaId, subcategoriaId: form.subcategoriaId,
          parcelaAtual: i + 1, parcelaTotal: parcelas, grupoParcelamento: grupoId,
          ...(parcelas === 1 && Number(form.multaJuros) > 0 ? { multaJuros: Number(form.multaJuros) } : {}),
          dataInclusao: null, dataRecebimento: null,
          status: i === 0 ? (form.statusInicial || "pendente") : "pendente",
          dataBaixa: i === 0 ? form.dataBaixa : null,
          contaPagamentoId: i === 0 ? form.contaPagamentoId : null
        };
      });
      next.transacoes = [...next.transacoes, ...novas];
      onChange(next, { tipoOperacao: "criação", entidade: "Transação", entidadeId: grupoId, detalhe: `${form.descricao}${parcelas > 1 ? ` em ${parcelas}x` : ""}` });
    } else {
      const ocorrencias = form.frequencia === "Única" ? 1 : Math.max(1, Number(form.repeticoes) || 1);
      const grupoId = uid();
      const novas = Array.from({ length: ocorrencias }, (_, i) => ({
        id: uid(), tipo: "Receita",
        descricao: ocorrencias > 1 ? `${form.descricao} (${i + 1}/${ocorrencias})` : form.descricao,
        valor: Number(form.valor),
        data: addPeriodoISO(form.data, i, form.frequencia),
        origemTipo: form.origemTipo, origemId: form.origemId,
        categoriaId: form.categoriaId, subcategoriaId: form.subcategoriaId,
        recorrencia: form.frequencia, ocorrenciaAtual: i + 1, ocorrenciaTotal: ocorrencias, grupoParcelamento: grupoId,
        dataInclusao: form.dataInclusao || hojeISO(),
        dataRecebimento: addPeriodoISO(form.dataRecebimento || form.data, i, form.frequencia),
        status: i === 0 ? (form.statusInicial || "pendente") : "pendente",
        dataBaixa: i === 0 ? form.dataBaixa : null,
        contaPagamentoId: i === 0 ? form.contaPagamentoId : null
      }));
      next.transacoes = [...next.transacoes, ...novas];
      onChange(next, { tipoOperacao: "criação", entidade: "Transação", entidadeId: grupoId, detalhe: `${form.descricao}${ocorrencias > 1 ? ` (${form.frequencia}, ${ocorrencias}x)` : ""}` });
    }
    setModal(null);
  };

  const alternarStatus = (tx) => {
    // Despesa de cartão precisa de uma conta pagadora para debitar de fato — não dá pra só marcar como paga.
    // Abre o mesmo fluxo de "Pagar Fatura", já restrito a esta transação.
    if (tx.status === "pendente" && tx.tipo === "Despesa" && tx.origemTipo === "cartao") {
      const cartao = (db.cartoes || []).find((c) => c.id === tx.origemId);
      setModalBaixa({ origemInicial: `cartao:${tx.origemId}`, contaPadraoInicial: cartao?.contaPadraoId || "", somenteIds: [tx.id] });
      return;
    }
    const novoStatus = tx.status === "pendente" ? "concluido" : "pendente";
    const next = { ...db, transacoes: db.transacoes.map((x) => x.id === tx.id ? { ...x, status: novoStatus } : x) };
    onChange(next, { tipoOperacao: "edição", entidade: "Transação", entidadeId: tx.id, detalhe: `${tx.descricao} → ${novoStatus}` });
  };

  const confirmarBaixaLote = ({ idsSelecionados, contaPagamentoId, dataBaixa, tipo, estorno }) => {
    const idsSet = new Set(idsSelecionados);
    const selecionadas = db.transacoes.filter((x) => idsSet.has(x.id));
    const totalValor = selecionadas.reduce((s, x) => s + (Number(x.valor) || 0), 0);
    const contaNome = db.contas.find((c) => c.id === contaPagamentoId)?.nomeConta || "";

    // Se as despesas quitadas vieram de cartão, a baixa não debita a conta sozinha — precisa da transação extra
    const debito = tipo === "Despesa"
      ? montarDebitoPagamentoFatura({ transacoesQuitadas: selecionadas, contaPagamentoId, dataBaixa, categorias: db.categorias, estorno })
      : null;

    const next = {
      ...db,
      categorias: debito ? debito.categorias : db.categorias,
      transacoes: [
        ...db.transacoes.map((x) => {
          if (!idsSet.has(x.id)) return x;
          const marcada = { ...x, status: "concluido", dataBaixa, contaPagamentoId: contaPagamentoId || x.origemId };
          if (debito && debito.idsQuitadosCartao.includes(x.id)) marcada.grupoPagamentoFatura = debito.grupoId;
          return marcada;
        }),
        ...(debito ? [debito.tx] : [])
      ]
    };
    onChange(next, {
      tipoOperacao: "edição",
      entidade: "Baixa em lote",
      entidadeId: uid(),
      detalhe: `${selecionadas.length} ${tipo === "Receita" ? "receita(s) recebida(s)" : "despesa(s) paga(s)"} via ${contaNome} — ${fmtBRL(totalValor)}${debito?.tx?.estornoValor ? ` (estorno de ${fmtBRL(debito.tx.estornoValor)}${debito.tx.estornoDescricao ? `: ${debito.tx.estornoDescricao}` : ""} — debitado ${fmtBRL(debito.tx.valor)})` : ""}`
    });
    setModalBaixa(null);
  };

  const pedirCancelar = (tx) => { if (parcelasDoGrupo(tx).length > 1) setAcaoGrupo({ acao: "cancelar", tx }); else cancelar(tx); };
  const pedirExcluir = (tx) => { if (parcelasDoGrupo(tx).length > 1 && !tx.grupoPagamentoFatura) setAcaoGrupo({ acao: "excluir", tx }); else setExcluindoTx(tx); };
  /* Cancelar/excluir uma parcela e, se escolhido, as próximas ou todas do mesmo lançamento.
     Só as pendentes entram junto; as já pagas/recebidas ficam, para não mexer em saldo nem em fatura fechada. */
  const aplicarAcaoGrupo = (acao, tx, escopo) => {
    const grupo = parcelasDoGrupo(tx);
    const idx = grupo.findIndex((x) => x.id === tx.id);
    const faixa = escopo === "todas" ? grupo : escopo === "proximas" ? grupo.slice(idx) : [tx];
    const alvos = new Set(faixa.filter((x) => x.id === tx.id || x.status === "pendente").map((x) => x.id));
    const puladas = faixa.length - alvos.size;
    let transacoes = db.transacoes;
    if (acao === "cancelar") transacoes = transacoes.map((x) => alvos.has(x.id) ? { ...x, status: "cancelado" } : x);
    else transacoes = transacoes.filter((x) => !alvos.has(x.id));
    onChange({ ...db, transacoes }, { tipoOperacao: "exclusão", entidade: "Transação", entidadeId: tx.id, detalhe: `${baseDescricaoTx(tx.descricao)} — ${alvos.size} parcela(s) ${acao === "cancelar" ? "canceladas (histórico preservado)" : "excluídas permanentemente"}${puladas ? `; ${puladas} já paga(s) mantida(s)` : ""}` });
    setAcaoGrupo(null);
  };

  const cancelar = (tx) => {
    const next = { ...db, transacoes: db.transacoes.map((x) => x.id === tx.id ? { ...x, status: "cancelado" } : x) };
    onChange(next, { tipoOperacao: "exclusão", entidade: "Transação", entidadeId: tx.id, detalhe: `${tx.descricao} (cancelada — histórico preservado)` });
  };

  const excluirTransacao = (tx) => {
    let restantes = db.transacoes.filter((x) => x.id !== tx.id);
    let reabertas = 0;
    // Se a transação excluída é um débito de pagamento de fatura, as despesas de cartão que ela quitou voltam a "pendente"
    if (tx.grupoPagamentoFatura) {
      restantes = restantes.map((x) => {
        if (x.grupoPagamentoFatura !== tx.grupoPagamentoFatura || x.origemTipo !== "cartao") return x;
        reabertas++;
        return { ...x, status: "pendente", dataBaixa: null, contaPagamentoId: null, grupoPagamentoFatura: undefined };
      });
    }
    const next = { ...db, transacoes: restantes };
    const detalheReabertura = reabertas > 0 ? ` — ${reabertas} despesa(s) de cartão voltaram a pendente` : "";
    onChange(next, { tipoOperacao: "exclusão", entidade: "Transação", entidadeId: tx.id, detalhe: `${tx.descricao} (excluída permanentemente)${detalheReabertura}` });
    setExcluindoTx(null);
  };

  const todas = db.transacoes || [];
  const noPeriodo = useMemo(() => todas
    .filter((tx) => !dataIni || (tx.data && tx.data >= dataIni))
    .filter((tx) => !dataFim || (tx.data && tx.data <= dataFim)),
    [todas, dataIni, dataFim]
  );
  const STATUS_ORDEM = { pendente: 0, concluido: 1, cancelado: 2 };
  const compararTx = (a, b) => {
    let cmp = 0;
    switch (sortCol) {
      case "descricao": cmp = (a.descricao || "").localeCompare(b.descricao || "", "pt-BR"); break;
      case "origem": cmp = origemNome(db, a).localeCompare(origemNome(db, b), "pt-BR"); break;
      case "cartao": cmp = (cartaoNome(db, a) || "").localeCompare(cartaoNome(db, b) || "", "pt-BR"); break;
      case "valor": cmp = (Number(a.valor) || 0) - (Number(b.valor) || 0); break;
      case "status": cmp = (STATUS_ORDEM[a.status] ?? 9) - (STATUS_ORDEM[b.status] ?? 9); break;
      case "data":
      default: cmp = (a.data || "").localeCompare(b.data || ""); break;
    }
    if (cmp === 0) cmp = (a.data || "").localeCompare(b.data || ""); // desempate estável por data
    return sortDir === "asc" ? cmp : -cmp;
  };
  const lista = useMemo(() => noPeriodo
    .filter((tx) => filtro === "todas" || tx.tipo === filtro)
    .filter((tx) => filtroStatus === "todos" || tx.status === filtroStatus)
    .filter((tx) => !filtroCategoria || tx.categoriaId === filtroCategoria)
    .filter((tx) => !filtroSubcategoria || tx.subcategoriaId === filtroSubcategoria)
    .filter((tx) => !filtroCartao || (tx.origemTipo === "cartao" && tx.origemId === filtroCartao))
    .filter((tx) => !busca.trim() || (tx.descricao || "").toLowerCase().includes(busca.trim().toLowerCase()))
    .sort(compararTx),
    [noPeriodo, filtro, filtroStatus, filtroCategoria, filtroSubcategoria, filtroCartao, busca, sortCol, sortDir, db]
  );

  // Seleção em lote: só vale o que está na lista filtrada atual (nada escondido por filtro é apagado sem querer)
  const selecionadasTx = lista.filter((tx) => selIds.has(tx.id));
  const totalSelecionadas = selecionadasTx.reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const todasMarcadas = lista.length > 0 && selecionadasTx.length === lista.length;
  const alternarSelTx = (id) => setSelIds((prev) => { const n = new Set(prev); if (n.has(id)) n.delete(id); else n.add(id); return n; });
  const alternarTodasTx = () => setSelIds(todasMarcadas ? new Set() : new Set(lista.map((tx) => tx.id)));
  const excluirSelecionadas = () => {
    const ids = new Set(selecionadasTx.map((tx) => tx.id));
    if (ids.size === 0) { setExcluindoVarias(false); return; }
    const gruposFatura = new Set(selecionadasTx.filter((tx) => tx.grupoPagamentoFatura).map((tx) => tx.grupoPagamentoFatura));
    let reabertas = 0;
    const restantes = db.transacoes.filter((x) => !ids.has(x.id)).map((x) => {
      if (!x.grupoPagamentoFatura || !gruposFatura.has(x.grupoPagamentoFatura) || x.origemTipo !== "cartao") return x;
      reabertas++;
      return { ...x, status: "pendente", dataBaixa: null, contaPagamentoId: null, grupoPagamentoFatura: undefined };
    });
    const nomes = selecionadasTx.slice(0, 5).map((tx) => tx.descricao).join(", ") + (selecionadasTx.length > 5 ? ` e mais ${selecionadasTx.length - 5}` : "");
    onChange({ ...db, transacoes: restantes }, { tipoOperacao: "exclusão", entidade: "Transação", entidadeId: selecionadasTx[0].id, detalhe: `${ids.size} transação(ões) excluída(s) permanentemente: ${nomes}${reabertas > 0 ? ` — ${reabertas} despesa(s) de cartão voltaram a pendente` : ""}` });
    setSelIds(new Set());
    setExcluindoVarias(false);
  };

  const categoriasDisponiveis = ordenarPorNome(db.categorias.filter((c) => c.status === "ativo"));
  const subcategoriasDisponiveis = ordenarPorNome(db.subcategorias.filter((s) => s.status === "ativo" && (!filtroCategoria || s.categoriaId === filtroCategoria)));
  const cartoesDisponiveis = (db.cartoes || []).filter((c) => c.status === "ativo");

  const mudarFiltroCategoria = (id) => { setFiltroCategoria(id); setFiltroSubcategoria(""); };

  const totalContasCartoes = db.contas.filter((c) => c.status === "ativo").length + (db.cartoes || []).filter((c) => c.status === "ativo").length;

  // Exclui o débito "PAGAMENTO DE FATURA DE CARTÃO" da soma: ele é só o registro interno de que o dinheiro saiu
  // da conta, mas o valor gasto já está contado nas despesas de cartão individuais que ele quitou — somar os
  // dois dobraria o valor. (Mesma regra já usada no Dashboard e no cálculo de "realizado" por categoria.)
  const somaOnde = (tipo, statusFn) => noPeriodo
    .filter((tx) => tx.tipo === tipo && statusFn(tx.status) && !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura))
    .reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  // Estorno/crédito informado ao pagar a fatura: abate das despesas (mesma regra do Dashboard), para os números baterem.
  const estornoDe = (arr) => arr.filter((tx) => tx.origemTipo === "conta" && tx.grupoPagamentoFatura && tx.status !== "cancelado" && Number(tx.estornoValor) > 0).reduce((s, tx) => s + Number(tx.estornoValor), 0);
  const resumo = [
    { label: "Despesa Pendente", valor: somaOnde("Despesa", (s) => s === "pendente"), icon: ArrowDownCircle, tone: t.accent },
    { label: "Despesa Total", valor: somaOnde("Despesa", (s) => s !== "cancelado") - estornoDe(noPeriodo), icon: ArrowDownCircle, tone: t.danger },
    { label: "Receita Pendente", valor: somaOnde("Receita", (s) => s === "pendente"), icon: ArrowUpCircle, tone: t.accent },
    { label: "Receita Total", valor: somaOnde("Receita", (s) => s !== "cancelado"), icon: ArrowUpCircle, tone: t.primary }
  ];

  // Total do que está visível na lista filtrada agora (respeitando todos os filtros ativos: tipo, status, categoria, cartão, período, busca) —
  // usado no chip "Total filtrado" entre as abas e os botões de ação, atualizando dinamicamente a cada mudança de filtro.
  // Mesma regra dos cards de cima: não soma o débito interno do pagamento de fatura (o gasto já está nas despesas do cartão)
  // nem as canceladas (a não ser que o filtro de status seja justamente "Cancelada").
  const paraTotal = lista.filter((tx) => !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura) && (filtroStatus === "cancelado" || tx.status !== "cancelado"));
  const totalDespesasListaFiltrada = paraTotal.filter((tx) => tx.tipo === "Despesa").reduce((s, tx) => s + (Number(tx.valor) || 0), 0) - estornoDe(lista);
  const totalReceitasListaFiltrada = paraTotal.filter((tx) => tx.tipo === "Receita").reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const totalFiltrado = filtro === "Receita"
    ? { label: "Total filtrado (Receitas)", valor: totalReceitasListaFiltrada, tone: t.primary }
    : filtro === "Despesa"
    ? { label: "Total filtrado (Despesas)", valor: totalDespesasListaFiltrada, tone: t.danger }
    : { label: "Total filtrado (Receitas − Despesas)", valor: totalReceitasListaFiltrada - totalDespesasListaFiltrada, tone: (totalReceitasListaFiltrada - totalDespesasListaFiltrada) >= 0 ? t.primary : t.danger };

  return (
    <div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 12, marginBottom: 18 }}>
        {resumo.map((r) => (
          <div key={r.label} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "14px 16px", boxShadow: t.shadow }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
              <span style={{ fontSize: 12, color: t.textMuted, fontWeight: 600 }}>{r.label}</span>
              <div style={{ width: 26, height: 26, borderRadius: 7, background: `${r.tone}18`, display: "flex", alignItems: "center", justifyContent: "center" }}>
                <r.icon size={13} color={r.tone} />
              </div>
            </div>
            <div className="mono" style={{ fontSize: 18, fontWeight: 600 }}>{fmtBRL(r.valor)}</div>
          </div>
        ))}
      </div>

      <div style={{ display: "flex", alignItems: "center", marginBottom: 16, flexWrap: "wrap", gap: 10 }}>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <div style={{ display: "flex", gap: 6, background: t.surfaceAlt, padding: 4, borderRadius: 10 }}>
            {[["todas", "Todas"], ["Receita", "Receitas"], ["Despesa", "Despesas"]].map(([id, label]) => (
              <button key={id} onClick={() => setFiltro(id)} style={{ padding: "7px 14px", borderRadius: 8, border: "none", fontSize: 12.5, fontWeight: 600, background: filtro === id ? t.surface : "transparent", color: filtro === id ? t.text : t.textMuted, boxShadow: filtro === id ? t.shadow : "none" }}>
                {label}
              </button>
            ))}
          </div>
          <div style={{ display: "flex", gap: 6, background: t.surfaceAlt, padding: 4, borderRadius: 10 }}>
            {[["todos", "Todos"], ["pendente", "Pendente"], ["concluido", "Pago/Recebido"], ["cancelado", "Cancelada"]].map(([id, label]) => (
              <button key={id} onClick={() => setFiltroStatus(id)} style={{ padding: "7px 14px", borderRadius: 8, border: "none", fontSize: 12.5, fontWeight: 600, background: filtroStatus === id ? t.surface : "transparent", color: filtroStatus === id ? t.text : t.textMuted, boxShadow: filtroStatus === id ? t.shadow : "none", whiteSpace: "nowrap" }}>
                {label}
              </button>
            ))}
          </div>
        </div>

        <div style={{ display: "flex", justifyContent: "center", flex: 1, minWidth: 220 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10, background: t.surface, border: `1.5px solid ${totalFiltrado.tone}`, borderRadius: 10, padding: "8px 18px" }}>
            <span style={{ fontSize: 11.5, color: t.textMuted, fontWeight: 600, whiteSpace: "nowrap" }}>{totalFiltrado.label}:</span>
            <span className="mono" style={{ fontSize: 15, fontWeight: 700, color: totalFiltrado.tone, whiteSpace: "nowrap" }}>{fmtBRL(totalFiltrado.valor)}</span>
          </div>
        </div>

        <div style={{ display: "flex", gap: 8 }}>
          <button onClick={() => setModalBaixa({})} style={{ ...btnGhost(t), fontWeight: 600 }}>
            <CheckCircle2 size={15} /> Dar Baixa em Lote
          </button>
          <button onClick={() => setModal({})} disabled={totalContasCartoes === 0} title={totalContasCartoes === 0 ? "Cadastre uma conta antes de lançar transações" : ""} style={{ ...btnPrimary(t), opacity: totalContasCartoes === 0 ? 0.5 : 1 }}>
            <Plus size={15} /> Nova Transação
          </button>
        </div>
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 16, flexWrap: "wrap", background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, padding: "8px 12px" }}>
        <span style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, color: t.textMuted, fontWeight: 600 }}><Calendar size={13} /> Período:</span>
        <InputData value={dataIni} onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIni || "").slice(0, 7)) setDataFim(fimDoMesISO(v)); setDataIni(v); }} onBlurAjuste={() => { if (dataIni && dataFim && dataIni > dataFim) setDataFim(fimDoMesISO(dataIni)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto", minWidth: 134, flexShrink: 0 }} />
        <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
        <InputData value={dataFim} onCommit={setDataFim} onBlurAjuste={() => { if (dataIni && dataFim && dataFim < dataIni) setDataIni(inicioDoMesISO(dataFim)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto", minWidth: 134, flexShrink: 0 }} />
        {(dataIni || dataFim) && (
          <button onClick={() => { setDataIni(""); setDataFim(""); }} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600 }}>
            <X size={12} /> limpar
          </button>
        )}
        <span style={{ width: 1, alignSelf: "stretch", background: t.border, margin: "0 2px" }} />
        <span style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, color: t.textMuted, fontWeight: 600 }}><CreditCard size={13} /> Cartão:</span>
        <select value={filtroCartao} onChange={(e) => setFiltroCartao(e.target.value)} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto" }}>
          <option value="">Todos</option>
          {cartoesDisponiveis.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
        </select>
        {filtroCartao && (
          <button onClick={() => setFiltroCartao("")} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600 }}>
            <X size={12} /> limpar
          </button>
        )}
        <span style={{ width: 1, alignSelf: "stretch", background: t.border, margin: "0 2px" }} />
        <div style={{ display: "flex", alignItems: "center", gap: 6, flex: 1, minWidth: 180 }}>
          <Search size={13} color={t.textMuted} style={{ flexShrink: 0 }} />
          <input value={busca} onChange={(e) => setBusca(e.target.value)} placeholder="Buscar descrição…"
            style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "100%" }} />
        </div>
        {busca && (
          <button onClick={() => setBusca("")} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600, flexShrink: 0 }}>
            <X size={12} /> limpar
          </button>
        )}
      </div>

      {totalContasCartoes === 0 && <EmptyState t={t} text="Cadastre pelo menos uma conta em “Contas” antes de lançar transações — toda transação precisa de uma origem." />}

      {selecionadasTx.length > 0 && (
        <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", background: `${t.primary}12`, border: `1px solid ${t.primary}55`, borderRadius: 10, padding: "9px 14px", marginBottom: 12 }}>
          <span style={{ fontSize: 13, fontWeight: 700, color: t.primary }}>{selecionadasTx.length} selecionada(s)</span>
          <span className="mono" style={{ fontSize: 12.5, color: t.textMuted }}>soma {fmtBRL(totalSelecionadas)}</span>
          <span style={{ flex: 1 }} />
          <button onClick={() => setSelIds(new Set())} style={{ background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600 }}>limpar seleção</button>
          {db.permiteDeletarMovimentacoes ? (
            <button onClick={() => setExcluindoVarias(true)} style={{ display: "flex", alignItems: "center", gap: 6, background: t.danger, color: "#fff", border: "none", borderRadius: 9, padding: "8px 14px", fontSize: 13, fontWeight: 600 }}>
              <Trash2 size={14} /> Apagar selecionadas
            </button>
          ) : (
            <span style={{ fontSize: 11.5, color: t.textMuted }}>Para apagar, ative “Permite deletar movimentações” em Configurações.</span>
          )}
        </div>
      )}

      {totalContasCartoes > 0 && (
        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, boxShadow: t.shadow, overflow: "hidden" }}>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", minWidth: 880, tableLayout: "fixed", borderCollapse: "collapse", fontSize: 13 }}>
              <colgroup>
                <col style={{ width: 42 }} />
                <col style={{ width: "12%" }} />
                <col style={{ width: "21%" }} />
                <col style={{ width: "18%" }} />
                <col style={{ width: "13%" }} />
                <col style={{ width: "11%" }} />
                <col style={{ width: "9%" }} />
                <col style={{ width: "13%" }} />
              </colgroup>
              <thead>
                <tr style={{ color: t.textMuted, textAlign: "left" }}>
                  <th style={{ ...thStyle, padding: "12px 0 12px 14px" }}>
                    <input type="checkbox" aria-label="Selecionar todas" title="Selecionar todas as transações da lista" checked={todasMarcadas} onChange={alternarTodasTx} style={{ width: 15, height: 15, cursor: "pointer" }} />
                  </th>
                  <th style={{ ...thStyle, padding: "12px 16px", cursor: "pointer", userSelect: "none" }} onClick={() => alternarOrdenacao("data")} title="Ordenar por data">
                    <div style={{ display: "flex", alignItems: "center", gap: 5 }}>Data {sortCol === "data" ? (sortDir === "asc" ? <ArrowUp size={11} color={t.primary} /> : <ArrowDown size={11} color={t.primary} />) : <ArrowUpDown size={11} style={{ opacity: 0.35 }} />}</div>
                  </th>
                  <th style={{ ...thStyle, padding: "12px 16px", cursor: "pointer", userSelect: "none" }} onClick={() => alternarOrdenacao("descricao")} title="Ordenar por descrição">
                    <div style={{ display: "flex", alignItems: "center", gap: 5 }}>Descrição {sortCol === "descricao" ? (sortDir === "asc" ? <ArrowUp size={11} color={t.primary} /> : <ArrowDown size={11} color={t.primary} />) : <ArrowUpDown size={11} style={{ opacity: 0.35 }} />}</div>
                  </th>
                  <th style={{ ...thStyle, padding: "12px 16px" }}>
                    <div style={{ display: "flex", flexDirection: "column", gap: 3 }}>
                      Categoria / Subcategoria
                      <div style={{ display: "flex", gap: 4 }}>
                        <select value={filtroCategoria} onChange={(e) => mudarFiltroCategoria(e.target.value)} title="Filtrar por categoria"
                          style={{ fontSize: 10.5, border: `1px solid ${t.border}`, borderRadius: 5, background: t.surface, color: t.text, padding: "1px 2px", fontWeight: 500, minWidth: 0, flex: 1 }}>
                          <option value="">Todas categorias</option>
                          {categoriasDisponiveis.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
                        </select>
                        <select value={filtroSubcategoria} onChange={(e) => setFiltroSubcategoria(e.target.value)} title="Filtrar por subcategoria"
                          style={{ fontSize: 10.5, border: `1px solid ${t.border}`, borderRadius: 5, background: t.surface, color: t.text, padding: "1px 2px", fontWeight: 500, minWidth: 0, flex: 1 }}>
                          <option value="">Todas subs</option>
                          {subcategoriasDisponiveis.map((s) => <option key={s.id} value={s.id}>{s.nome}</option>)}
                        </select>
                      </div>
                    </div>
                  </th>
                  <th style={{ ...thStyle, padding: "12px 16px", cursor: "pointer", userSelect: "none" }} onClick={() => alternarOrdenacao("origem")} title="Agrupar por origem (conta ou cartão)">
                    <div style={{ display: "flex", alignItems: "center", gap: 5 }}>Origem {sortCol === "origem" ? (sortDir === "asc" ? <ArrowUp size={11} color={t.primary} /> : <ArrowDown size={11} color={t.primary} />) : <ArrowUpDown size={11} style={{ opacity: 0.35 }} />}</div>
                  </th>
                  <th style={{ ...thStyle, padding: "12px 16px", cursor: "pointer", userSelect: "none" }} onClick={() => alternarOrdenacao("valor")} title="Ordenar por valor">
                    <div style={{ display: "flex", alignItems: "center", gap: 5 }}>Valor {sortCol === "valor" ? (sortDir === "asc" ? <ArrowUp size={11} color={t.primary} /> : <ArrowDown size={11} color={t.primary} />) : <ArrowUpDown size={11} style={{ opacity: 0.35 }} />}</div>
                  </th>
                  <th style={{ ...thStyle, padding: "12px 16px", cursor: "pointer", userSelect: "none" }} onClick={() => alternarOrdenacao("status")} title="Agrupar por status">
                    <div style={{ display: "flex", alignItems: "center", gap: 5 }}>Status {sortCol === "status" ? (sortDir === "asc" ? <ArrowUp size={11} color={t.primary} /> : <ArrowDown size={11} color={t.primary} />) : <ArrowUpDown size={11} style={{ opacity: 0.35 }} />}</div>
                  </th>
                  <th style={{ ...thStyle, padding: "12px 16px" }}></th>
                </tr>
              </thead>
              <tbody>
                {lista.length === 0 && (
                  <tr>
                    <td colSpan={8} style={{ padding: "32px 16px" }}>
                      <div style={{ display: "flex", flexDirection: "column", alignItems: "center", textAlign: "center", gap: 6, color: t.textMuted }}>
                        <SearchX size={22} color={t.textMuted} />
                        <span style={{ fontSize: 13 }}>Nenhuma transação encontrada com os filtros atuais.</span>
                        <span style={{ fontSize: 11.5 }}>Ajuste o período, categoria, cartão ou busca acima para ver outros resultados.</span>
                      </div>
                    </td>
                  </tr>
                )}
                {lista.slice(0, qtdVisivel).map((tx) => (
                  <tr key={tx.id} style={{ opacity: tx.status === "cancelado" ? 0.5 : 1, background: selIds.has(tx.id) ? `${t.primary}0F` : undefined }}>
                    <td style={{ ...tdStyle(t), padding: "10px 0 10px 14px" }}>
                      <input type="checkbox" aria-label={`Selecionar ${tx.descricao}`} checked={selIds.has(tx.id)} onChange={() => alternarSelTx(tx.id)} style={{ width: 15, height: 15, cursor: "pointer" }} />
                    </td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", overflowWrap: "anywhere" }}>{dataBR(tx.data)}</td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px", overflowWrap: "anywhere" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 7, flexWrap: "wrap" }}>
                        {tx.tipo === "Receita" ? <ArrowUpCircle size={14} color={t.primary} /> : <ArrowDownCircle size={14} color={t.danger} />}
                        <span>{tx.descricao}</span>
                        {tx.osNumero && <span title="Gerada por uma Ordem de Serviço de veículo" style={{ fontSize: 10.5, fontWeight: 700, color: t.primary, background: `${t.primary}18`, padding: "1px 6px", borderRadius: 5 }}><Wrench size={9} style={{ marginRight: 3, display: "inline" }} />{fmtNumeroOS(tx.osNumero)}</span>}
                        {Number(tx.multaJuros) > 0 && <span title="O valor já inclui a multa/juros" style={{ fontSize: 10.5, fontWeight: 700, color: t.danger, background: `${t.danger}18`, padding: "1px 6px", borderRadius: 5, whiteSpace: "nowrap" }}>c/ multa/juros {fmtBRL(tx.multaJuros)}</span>}
                        {tx.compraId && <span title="Gerada pela Lista de Compras" style={{ fontSize: 10.5, fontWeight: 700, color: t.primary, background: `${t.primary}18`, padding: "1px 6px", borderRadius: 5 }}><ShoppingCart size={9} style={{ marginRight: 3, display: "inline" }} />Compra</span>}
                        {tx.abastecimentoId && <span title="Gerada por um abastecimento de veículo" style={{ fontSize: 10.5, fontWeight: 700, color: t.primary, background: `${t.primary}18`, padding: "1px 6px", borderRadius: 5 }}><Fuel size={9} style={{ marginRight: 3, display: "inline" }} />Abastecimento</span>}
                        {tx.parcelaTotal > 1 && <span style={{ fontSize: 10.5, color: t.textMuted, background: t.surfaceAlt, padding: "1px 6px", borderRadius: 5 }}><Repeat size={9} style={{ marginRight: 3, display: "inline" }} />{tx.parcelaAtual}/{tx.parcelaTotal}</span>}
                        {tx.ocorrenciaTotal > 1 && <span style={{ fontSize: 10.5, color: t.textMuted, background: t.surfaceAlt, padding: "1px 6px", borderRadius: 5 }}><Repeat size={9} style={{ marginRight: 3, display: "inline" }} />{tx.recorrencia}</span>}
                      </div>
                      {tx.osNumero && <div style={{ fontSize: 10.5, color: t.textMuted, marginTop: 2 }}>OS de {dataBR(tx.osData)} · total {fmtBRL(tx.osTotal)}{tx.parcelaTotal > 1 ? ` em ${tx.parcelaTotal}x de ${fmtBRL(tx.osTotal / tx.parcelaTotal)}` : " à vista"}</div>}
                      {tx.tipo === "Receita" && tx.dataRecebimento && tx.dataRecebimento !== tx.data && <div style={{ fontSize: 10.5, color: t.textMuted, marginTop: 2 }}>Previsão de recebimento: {dataBR(tx.dataRecebimento)}</div>}
                    </td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px", overflowWrap: "anywhere" }}>
                      {categoriaNome(db, tx) ? <span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}><Tags size={11} color={t.textMuted} />{categoriaNome(db, tx)}</span> : <span style={{ color: t.textMuted }}>—</span>}
                      {subcategoriaNome(db, tx) && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 2 }}>{subcategoriaNome(db, tx)}</div>}
                    </td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px", overflowWrap: "anywhere" }}>
                      <span style={{ display: "inline-flex", alignItems: "center", gap: 5 }}>
                        {tx.origemTipo === "cartao" ? <CreditCard size={12} color={t.textMuted} /> : <Wallet size={12} color={t.textMuted} />}
                        {origemNome(db, tx)}
                      </span>
                    </td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", color: tx.tipo === "Receita" ? t.primary : t.danger, fontWeight: 600 }}>
                      {tx.tipo === "Receita" ? "+" : "−"} {fmtBRL(tx.valor)}
                    </td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px" }}>
                      <StatusTag t={t} status={tx.status} tipo={tx.tipo} />
                    </td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px" }}>
                      <div style={{ display: "flex", gap: 6, justifyContent: "flex-end" }}>
                        {tx.status !== "cancelado" && (
                          <>
                            <IconBtn t={t} title={tx.status === "pendente" ? (tx.tipo === "Receita" ? "Marcar como recebida" : "Marcar como paga") : "Marcar como pendente"} onClick={() => alternarStatus(tx)}><CheckCircle2 size={13} /></IconBtn>
                            <IconBtn t={t} title="Editar" onClick={() => setModal({ dado: tx })}><Pencil size={13} /></IconBtn>
                            <IconBtn t={t} title="Cancelar (mantém histórico)" danger onClick={() => pedirCancelar(tx)}><Ban size={13} /></IconBtn>
                          </>
                        )}
                        {db.permiteDeletarMovimentacoes && (
                          <IconBtn t={t} title="Excluir de vez" danger onClick={() => pedirExcluir(tx)}><Trash2 size={13} /></IconBtn>
                        )}
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {lista.length > qtdVisivel && (
            <div style={{ display: "flex", justifyContent: "center", padding: "14px 0 4px" }}>
              <button onClick={() => setQtdVisivel((n) => n + 40)} style={btnGhost(t)}>
                Mostrar mais ({lista.length - qtdVisivel} restantes)
              </button>
            </div>
          )}
        </div>
      )}

      {modal && <ModalTransacao t={t} db={db} dado={modal.dado} tipoInicial={modal.tipoInicial} onClose={() => setModal(null)} onSave={salvar} onQuickAddSubcategoria={criarSubcategoriaRapida} />}
      {perguntaParcelas && (() => {
        const { form, tx, grupo, mudouOrigem, mudouClassif, mudouDescricao, mudouValor } = perguntaParcelas;
        const idx = grupo.findIndex((x) => x.id === tx.id);
        const proximas = grupo.length - idx - 1;
        const ehReceita = tx.tipo === "Receita";
        const palavra = ehReceita ? "ocorrência" : "parcela";
        const quitadasOutras = grupo.filter((x) => x.id !== tx.id && x.status !== "pendente").length;
        const nomeOrigem = (tipo, id) => tipo === "cartao" ? (db.cartoes || []).find((c) => c.id === id)?.nome : db.contas.find((c) => c.id === id)?.nomeConta;
        const nomeCat = (id) => db.categorias.find((c) => c.id === id)?.nome || "Sem categoria";
        const nomeSub = (id) => db.subcategorias.find((c) => c.id === id)?.nome;
        const opcao = (escopo, titulo, sub, destaque) => (
          <button onClick={() => aplicarEdicao(form, escopo)} style={{ width: "100%", textAlign: "left", display: "block", padding: "11px 13px", borderRadius: 10, marginBottom: 8, border: `1px solid ${destaque ? t.primary : t.border}`, background: destaque ? `${t.primary}12` : t.surfaceAlt, color: t.text }}>
            <div style={{ fontSize: 13, fontWeight: 700, color: destaque ? t.primary : t.text }}>{titulo}</div>
            <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 2 }}>{sub}</div>
          </button>
        );
        return (
          <ModalShell t={t} title="Alterar as outras parcelas também?" onClose={() => setPerguntaParcelas(null)}>
            <p style={{ fontSize: 12.5, marginBottom: 10, lineHeight: 1.5 }}>
              Este lançamento tem <strong>{grupo.length} {palavra}s</strong> (esta é a {idx + 1}ª). Você alterou:
            </p>
            <div style={{ background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 10, padding: "9px 12px", marginBottom: 14, fontSize: 12, lineHeight: 1.7 }}>
              {mudouOrigem && <div><Wallet size={11} style={{ display: "inline", marginRight: 5 }} />{ehReceita ? "Conta" : "Conta/cartão"}: <span style={{ color: t.textMuted, textDecoration: "line-through" }}>{nomeOrigem(tx.origemTipo, tx.origemId) || "—"}</span> → <strong>{nomeOrigem(form.origemTipo, form.origemId) || "—"}</strong></div>}
              {mudouDescricao && <div><Pencil size={11} style={{ display: "inline", marginRight: 5 }} />Descrição: <span style={{ color: t.textMuted, textDecoration: "line-through" }}>{baseDescricaoTx(tx.descricao)}</span> → <strong>{baseDescricaoTx(form.descricao)}</strong></div>}
              {mudouValor && <div><Wallet size={11} style={{ display: "inline", marginRight: 5 }} />Valor: <span style={{ color: t.textMuted, textDecoration: "line-through" }}>{fmtBRL(tx.valor)}</span> → <strong>{fmtBRL(form.valor)}</strong></div>}
              {mudouClassif && <div><Tags size={11} style={{ display: "inline", marginRight: 5 }} />Categoria: <span style={{ color: t.textMuted, textDecoration: "line-through" }}>{nomeCat(tx.categoriaId)}{nomeSub(tx.subcategoriaId) ? ` › ${nomeSub(tx.subcategoriaId)}` : ""}</span> → <strong>{nomeCat(form.categoriaId)}{nomeSub(form.subcategoriaId) ? ` › ${nomeSub(form.subcategoriaId)}` : ""}</strong></div>}
            </div>
            {opcao("esta", `Só esta ${palavra}`, "As outras continuam como estão.")}
            {proximas > 0 && idx > 0 && opcao("proximas", `Esta e as próximas (${proximas + 1})`, `Da ${idx + 1}ª até a ${grupo.length}ª. As anteriores não mudam.`)}
            {opcao("todas", `Todas as ${grupo.length} ${palavra}s`, "Aplica a mudança no lançamento inteiro.", true)}
            {mudouValor && quitadasOutras > 0 && (
              <p style={{ fontSize: 11, color: t.textMuted, marginTop: 4, lineHeight: 1.5 }}>
                <AlertTriangle size={11} style={{ display: "inline", marginRight: 4, color: t.accent }} />
                O valor não é alterado nas {palavra}s já {ehReceita ? "recebidas" : "pagas"} ou canceladas ({quitadasOutras}), para não distorcer saldos e faturas já fechadas.
              </p>
            )}
            {mudouOrigem && quitadasOutras > 0 && (
              <p style={{ fontSize: 11, color: t.textMuted, marginTop: 4, lineHeight: 1.5 }}>
                <AlertTriangle size={11} style={{ display: "inline", marginRight: 4, color: t.accent }} />
                A {ehReceita ? "conta" : "conta/cartão"} não é trocada nas {palavra}s já {ehReceita ? "recebidas" : "pagas"} ou canceladas ({quitadasOutras}), para não alterar saldos e faturas já fechadas. A categoria é trocada em todas.
              </p>
            )}
          </ModalShell>
        );
      })()}
      {modalBaixa && <ModalBaixaLote t={t} db={db} origemInicial={modalBaixa.origemInicial} contaPadraoInicial={modalBaixa.contaPadraoInicial} somenteIds={modalBaixa.somenteIds} onClose={() => setModalBaixa(null)} onConfirmar={confirmarBaixaLote} />}
      {excluindoVarias && (
        <ModalConfirmarExclusao t={t} titulo="Excluir Transações" textoConfirmar={`Excluir ${selecionadasTx.length}`}
          mensagem={`Excluir de vez ${selecionadasTx.length} transação(ões) selecionada(s), somando ${fmtBRL(totalSelecionadas)}?${selecionadasTx.some((tx) => tx.grupoPagamentoFatura) ? " Entre elas há pagamento de fatura: as despesas de cartão quitadas por ele voltam a pendente." : ""}`}
          onClose={() => setExcluindoVarias(false)}
          onConfirmar={excluirSelecionadas}
        />
      )}
      {acaoGrupo && (() => {
        const { acao, tx } = acaoGrupo;
        const grupo = parcelasDoGrupo(tx);
        const idx = grupo.findIndex((x) => x.id === tx.id);
        const palavra = tx.tipo === "Receita" ? "ocorrência" : "parcela";
        const pend = (lista) => lista.filter((x) => x.id === tx.id || x.status === "pendente").length;
        const proxLista = grupo.slice(idx), todasLista = grupo;
        const verbo = acao === "cancelar" ? "Cancelar" : "Excluir";
        const opcao = (escopo, titulo, sub, perigo) => (
          <button onClick={() => aplicarAcaoGrupo(acao, tx, escopo)} style={{ width: "100%", textAlign: "left", display: "block", padding: "11px 13px", borderRadius: 10, marginBottom: 8, border: `1px solid ${perigo ? t.danger : t.border}`, background: "transparent", cursor: "pointer", color: t.text, fontFamily: "inherit" }}>
            <div style={{ fontSize: 13, fontWeight: 700, color: perigo ? t.danger : t.text }}>{titulo}</div>
            <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 2 }}>{sub}</div>
          </button>
        );
        const puladasTodas = todasLista.length - pend(todasLista);
        return (
          <ModalShell t={t} title={`${verbo} as outras ${palavra}s também?`} onClose={() => setAcaoGrupo(null)}>
            <p style={{ fontSize: 12.5, marginBottom: 12, lineHeight: 1.5 }}>
              <strong>{baseDescricaoTx(tx.descricao)}</strong> tem <strong>{grupo.length} {palavra}s</strong> (esta é a {idx + 1}ª, {fmtBRL(tx.valor)}).
              {acao === "excluir" ? " A exclusão é definitiva." : " O histórico é mantido."}
            </p>
            {opcao("esta", `Só esta ${palavra}`, "As outras continuam como estão.")}
            {idx > 0 && opcao("proximas", `Esta e as próximas (${pend(proxLista)})`, `Da ${idx + 1}ª até a ${grupo.length}ª. As anteriores não mudam.`, acao === "excluir")}
            {opcao("todas", `Todas as ${palavra}s pendentes (${pend(todasLista)})`, "O lançamento inteiro, exceto o que já foi pago.", acao === "excluir")}
            {puladasTodas > 0 && (
              <p style={{ fontSize: 11, color: t.textMuted, marginTop: 4, lineHeight: 1.5 }}>
                <AlertTriangle size={11} style={{ display: "inline", marginRight: 4, color: t.accent }} />
                {puladasTodas} {palavra}(s) já paga(s)/recebida(s) ou cancelada(s) não entram junto, para não alterar saldos e faturas já fechadas.
              </p>
            )}
          </ModalShell>
        );
      })()}
      {excluindoTx && (
        <ModalConfirmarExclusao t={t} titulo="Excluir Transação"
          mensagem={`Excluir "${excluindoTx.descricao}" (${fmtBRL(excluindoTx.valor)}) de vez?`}
          onClose={() => setExcluindoTx(null)}
          onConfirmar={() => excluirTransacao(excluindoTx)}
        />
      )}
    </div>
  );
});

function StatusTag({ t, status, tipo }) {
  const map = {
    pendente: { label: "Pendente", color: t.accent },
    concluido: { label: tipo === "Receita" ? "Recebida" : "Paga", color: t.primary },
    cancelado: { label: "Cancelada", color: t.textMuted }
  };
  const s = map[status] || map.pendente;
  return <span style={{ background: `${s.color}18`, color: s.color, padding: "2px 8px", borderRadius: 6, fontWeight: 600, fontSize: 11 }}>{s.label}</span>;
}

function ModalTransacao({ t, db, dado, tipoInicial, onClose, onSave, onQuickAddSubcategoria }) {
  const [tipo, setTipo] = useState(dado?.tipo || tipoInicial || "Despesa");
  const [descricao, setDescricao] = useState(dado?.descricao || "");
  // no lançamento já salvo, "valor" é o total (valor + multa/juros): separa de novo para editar cada parte
  const [centavos, setCentavos] = useState(Math.round(((Number(dado?.valor) || 0) - (Number(dado?.multaJuros) || 0)) * 100));
  const [centavosMulta, setCentavosMulta] = useState(Math.round((Number(dado?.multaJuros) || 0) * 100));
  const [data, setData] = useState(dado?.data || hojeISO());
  const [parcelas, setParcelas] = useState(dado?.parcelaTotal || 1);
  const [frequencia, setFrequencia] = useState(dado?.recorrencia || "Única");
  const [repeticoes, setRepeticoes] = useState(dado?.ocorrenciaTotal || 1);
  const [modoDespesa, setModoDespesa] = useState("vista"); // "vista" | "parcelada" | "fixa" (só ao criar uma despesa)
  const [mesesFixa, setMesesFixa] = useState(12);
  const [contaId, setContaId] = useState(dado?.origemTipo === "conta" ? dado.origemId : "");
  const [cartaoId, setCartaoId] = useState(dado?.origemTipo === "cartao" ? dado.origemId : "");
  const [categoriaId, setCategoriaId] = useState(dado?.categoriaId || "");
  const [subcategoriaId, setSubcategoriaId] = useState(dado?.subcategoriaId || "");
  const [novaSubAberta, setNovaSubAberta] = useState(false);
  const [novaSubNome, setNovaSubNome] = useState("");
  const [dataVencimento, setDataVencimento] = useState(dado?.data || hojeISO());
  // Receita: "Data prevista de recebimento" define o mês em que ela é alocada (e a base da recorrência).
  // "Data de inclusão" é só informativa: fixa em hoje ao criar e nunca editável. Receitas antigas sem esse dado ficam sem.
  const [dataInclusao] = useState(dado ? (dado.dataInclusao || "") : hojeISO());
  const [dataRecebimento, setDataRecebimento] = useState(dado?.data || hojeISO());
  const [jaPaga, setJaPaga] = useState(dado ? dado.status === "concluido" : false);
  const [alertaOrcamento, setAlertaOrcamento] = useState(null); // { pct, categoriaNome, planejado, totalComEsse }

  const contasAtivas = db.contas.filter((c) => c.status === "ativo");
  const cartoesAtivos = (db.cartoes || []).filter((c) => c.status === "ativo");
  // "Pagamento de Fatura" e "Transferência entre Contas" são categorias internas (geradas pelo sistema):
  // ficam fora desta lista, exceto quando o lançamento em edição já usa uma delas.
  const categoriasFiltradas = ordenarPorNome(db.categorias.filter((c) => c.tipo === tipo && c.status === "ativo" && (!ehCategoriaSistema(c) || c.id === dado?.categoriaId)));
  const subcategoriasFiltradas = ordenarPorNome(db.subcategorias.filter((s) => s.categoriaId === categoriaId && s.status === "ativo"));
  const podeRepetir = !dado; // parcelamento/recorrência definidos só na criação; edição altera o lançamento individual

  const trocarTipo = (novoTipo) => { setTipo(novoTipo); setCategoriaId(""); setSubcategoriaId(""); };
  const trocarCategoria = (id) => { setCategoriaId(id); setSubcategoriaId(""); };

  const origemEscolhida = contaId ? { tipo: "conta", id: contaId } : (cartaoId ? { tipo: "cartao", id: cartaoId } : null);
  const valor = centavos / 100;
  // Multa/juros: somada ao valor da despesa. Aparece ao lançar à vista e ao editar um lançamento (parcela/mês inclusive);
  // em parcelada/fixa na criação fica oculta — se uma parcela atrasar, edite-a e informe a multa nela.
  const multaVisivel = tipo === "Despesa" && (!podeRepetir || modoDespesa === "vista");
  const multa = multaVisivel ? centavosMulta / 100 : 0;
  const valorTotalLanc = Math.round((valor + multa) * 100) / 100;
  const dataFinal = tipo === "Despesa" ? dataVencimento : dataRecebimento;
  // categoria obrigatória; lançamentos antigos já sem categoria podem ser editados sem escolher uma
  const escolheTipoDespesa = podeRepetir && tipo === "Despesa";
  const parcelasEfetivas = escolheTipoDespesa && modoDespesa === "parcelada" ? Math.max(1, Number(parcelas) || 1) : 1;
  const mesesAteDezembro = dataVencimento ? 12 - Number(dataVencimento.slice(5, 7)) + 1 : 0;
  const repeticaoOk = !escolheTipoDespesa || (modoDespesa === "parcelada" ? Number(parcelas) >= 2 : modoDespesa === "fixa" ? (Number(mesesFixa) >= 2 && Number(mesesFixa) <= 60) : true);
  const valido = descricao.trim() && valor > 0 && origemEscolhida && dataFinal && (categoriaId || (dado && !dado.categoriaId)) && repeticaoOk;

  const montarPayload = () => ({
    id: dado?.id,
    tipo, descricao: descricao.trim(), valor: valorTotalLanc,
    multaJuros: multa > 0 ? multa : undefined,
    data: dataFinal,
    parcelas: podeRepetir ? parcelasEfetivas : undefined,
    modoDespesa: escolheTipoDespesa ? modoDespesa : undefined,
    mesesFixa: escolheTipoDespesa && modoDespesa === "fixa" ? Math.max(2, Math.min(60, Number(mesesFixa) || 2)) : undefined,
    frequencia: podeRepetir ? frequencia : undefined,
    repeticoes: podeRepetir ? Math.max(1, Number(repeticoes) || 1) : undefined,
    origemTipo: origemEscolhida.tipo, origemId: origemEscolhida.id,
    categoriaId: categoriaId || null,
    subcategoriaId: subcategoriaId || null,
    dataInclusao: tipo === "Receita" ? (dataInclusao || null) : null,
    dataRecebimento: tipo === "Receita" ? dataRecebimento : null,
    statusInicial: jaPaga ? "concluido" : "pendente",
    dataBaixa: jaPaga ? hojeISO() : null,
    contaPagamentoId: jaPaga && origemEscolhida.tipo === "conta" ? origemEscolhida.id : null
  });

  const salvar = () => {
    // Despesa com categoria e orçamento definido: avisa se, somando esse lançamento, passa de 50% do planejado no mês
    // Referência de planejado = a MESMA do banner "Meta x Atual" e da aba Planejamento (metaEfetivaCategoria):
    //  - meta em % (definida no Planejamento ou padrão 50/30/10/10) × receita do mês → alerta a partir de 80%
    //  - Investimentos: não alerta (investir mais que a meta é bom)
    //  - orçamento antigo em R$ → alerta a partir de 50%, como antes
    if (tipo === "Despesa" && categoriaId) {
      const [anoTx, mesTx] = dataFinal.split("-").map(Number);
      const noMesTx = (tx) => { if (!tx.data) return false; const [y, m] = tx.data.split("-").map(Number); return y === anoTx && m === mesTx; };
      const ativaTx = (tx) => tx.status !== "cancelado" && !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura);
      const categoriaNomeAtual = db.categorias.find((c) => c.id === categoriaId)?.nome || "";
      const classe = normalizarNomeCategoria(categoriaNomeAtual);
      const receitaMes = receitaDoMes(db.transacoes, anoTx, mesTx - 1, dado?.id);
      const meta = classe === "INVESTIMENTOS" ? null : metaEfetivaCategoria(db, categoriaId, anoTx, mesTx - 1, receitaMes);
      const planejado = meta?.planejado || 0;
      const baseMeta = meta && meta.origem !== "valor" ? meta.pct : null;
      const limiteAlerta = baseMeta != null ? 80 : 50;

      if (planejado > 0) {
        const parcelasNum = podeRepetir ? parcelasEfetivas : 1;
        const valorNesteMes = parcelasNum > 1 ? Math.round((valorTotalLanc / parcelasNum) * 100) / 100 : valorTotalLanc;
        const jaGasto = (db.transacoes || [])
          .filter((tx) => tx.id !== dado?.id && tx.tipo === "Despesa" && ativaTx(tx) && tx.categoriaId === categoriaId && noMesTx(tx))
          .reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
        const totalComEsse = jaGasto + valorNesteMes;
        const pct = (totalComEsse / planejado) * 100;
        if (pct >= limiteAlerta) {
          const pctReceita = baseMeta != null ? (totalComEsse / receitaMes) * 100 : null;
          setAlertaOrcamento({ pct, categoriaNome: categoriaNomeAtual, planejado, totalComEsse, baseMeta, pctReceita });
          return;
        }
      }
    }
    onSave(montarPayload());
  };

  return (
    <ModalShell t={t} title={dado ? "Editar Transação" : "Nova Transação"} onClose={onClose}>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 12 }}>
        {["Despesa", "Receita"].map((op) => (
          <button key={op} onClick={() => trocarTipo(op)} style={{ padding: "9px 0", borderRadius: 9, border: `1px solid ${tipo === op ? t.primary : t.border}`, background: tipo === op ? `${t.primary}18` : "transparent", color: tipo === op ? t.primary : t.text, fontWeight: 600, fontSize: 13 }}>
            {op}
          </button>
        ))}
      </div>

      <Field label="Descrição" t={t} icon={<Receipt size={14} />}>
        <input value={descricao} onChange={(e) => setDescricao(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: SUPERMERCADO, SALÁRIO…" />
      </Field>
      {escolheTipoDespesa && (
        <div style={{ margin: "0 0 12px" }}>
          <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 6 }}>Tipo de lançamento</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 8 }}>
            {[["vista", "À vista"], ["parcelada", "Parcelada"], ["fixa", "Despesa fixa"]].map(([id, rotulo]) => (
              <button key={id} type="button" onClick={() => { setModoDespesa(id); if (id === "parcelada" && Number(parcelas) < 2) setParcelas(2); if (id === "fixa" && Number(mesesFixa) < 2) setMesesFixa(12); }}
                style={{ padding: "9px 4px", borderRadius: 9, border: `1px solid ${modoDespesa === id ? t.primary : t.border}`, background: modoDespesa === id ? `${t.primary}18` : "transparent", color: modoDespesa === id ? t.primary : t.text, fontWeight: 600, fontSize: 12.5 }}>
                {rotulo}
              </button>
            ))}
          </div>
        </div>
      )}
      <Field label={escolheTipoDespesa && modoDespesa === "parcelada" ? "Valor total" : escolheTipoDespesa && modoDespesa === "fixa" ? "Valor mensal" : "Valor"} t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
        <CurrencyInput t={t} centavos={centavos} onChange={setCentavos} placeholder="0,00" />
      </Field>
      {multaVisivel && (
        <>
          <Field label="Multa / juros em R$ (opcional)" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
            <CurrencyInput t={t} centavos={centavosMulta} onChange={setCentavosMulta} placeholder="0,00" />
          </Field>
          {multa > 0 && (
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 10, padding: "9px 12px", margin: "-4px 0 12px", fontSize: 12.5 }}>
              <span style={{ color: t.textMuted }}>Total da despesa (valor + multa/juros)</span>
              <strong className="mono" style={{ color: t.danger }}>{fmtBRL(valorTotalLanc)}</strong>
            </div>
          )}
        </>
      )}

      {tipo === "Despesa" && (
        <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 10, margin: "0 0 12px" }}>
          <Field label="Conta" t={t} icon={<Wallet size={14} />}>
            <select value={contaId} onChange={(e) => { setContaId(e.target.value); if (e.target.value) setCartaoId(""); }} style={selectStyle(t)}>
              <option value="">Nenhuma</option>
              {contasAtivas.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
            </select>
          </Field>
          <Field label="Cartão" t={t} icon={<CreditCard size={14} />}>
            <select value={cartaoId} onChange={(e) => {
              const novoCartaoId = e.target.value;
              setCartaoId(novoCartaoId);
              if (novoCartaoId) {
                setContaId("");
                const cartaoEscolhido = cartoesAtivos.find((c) => c.id === novoCartaoId);
                const vencimentoCartao = cartaoEscolhido ? proximaDataDoMes(cartaoEscolhido.diaVencimento) : null;
                if (vencimentoCartao) setDataVencimento(vencimentoCartao);
              }
            }} style={selectStyle(t)}>
              <option value="">Nenhum</option>
              {cartoesAtivos.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
            </select>
          </Field>
        </div>
      )}
      {tipo === "Despesa" && (
        <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px" }}>
          {cartoesAtivos.length === 0 ? "Nenhum cartão cadastrado ainda — " : ""}Selecione apenas uma origem: conta OU cartão.
        </p>
      )}

      {tipo === "Despesa" ? (
        <Field label="Data de vencimento" t={t} icon={<CalendarClock size={14} />}>
          <input type="date" value={dataVencimento} onChange={(e) => setDataVencimento(e.target.value)} style={inputStyle(t)} />
        </Field>
      ) : (
        <>
          <Field label="Data prevista de recebimento" t={t} icon={<Calendar size={14} />}>
            <input type="date" value={dataRecebimento} onChange={(e) => setDataRecebimento(e.target.value)} style={inputStyle(t)} />
          </Field>
          <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px", lineHeight: 1.5 }}>A receita entra no mês desta data. Nas recorrentes, os meses seguintes são contados a partir dela.</p>
        </>
      )}

      {escolheTipoDespesa && modoDespesa === "fixa" && (
        <>
          <Field label="Repetir por quantos meses" t={t} icon={<Repeat size={14} />}>
            <input type="number" min="2" max="60" value={mesesFixa} onChange={(e) => setMesesFixa(e.target.value)} style={inputStyle(t)} />
            <span style={{ fontSize: 12, color: t.textMuted, paddingRight: 4 }}>{Number(mesesFixa) >= 2 && dataVencimento ? `até ${rotuloMesISO(addMonthsISO(dataVencimento, Number(mesesFixa) - 1).slice(0, 7))}` : ""}</span>
          </Field>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", margin: "-4px 0 8px" }}>
            {mesesAteDezembro >= 2 && <button type="button" onClick={() => setMesesFixa(mesesAteDezembro)} style={{ padding: "5px 11px", borderRadius: 8, border: `1px solid ${Number(mesesFixa) === mesesAteDezembro ? t.primary : t.border}`, background: "transparent", color: t.text, fontSize: 12, fontWeight: 600 }}>Até dezembro ({mesesAteDezembro})</button>}
            <button type="button" onClick={() => setMesesFixa(12)} style={{ padding: "5px 11px", borderRadius: 8, border: `1px solid ${Number(mesesFixa) === 12 ? t.primary : t.border}`, background: "transparent", color: t.text, fontSize: 12, fontWeight: 600 }}>12 meses</button>
          </div>
          {Number(mesesFixa) >= 2 && valor > 0 && <p style={{ fontSize: 12, color: t.textMuted, margin: "0 0 10px" }}>{mesesFixa} lançamentos de <strong className="mono" style={{ color: t.text }}>{fmtBRL(valor)}</strong> · total <strong className="mono" style={{ color: t.text }}>{fmtBRL(valor * Number(mesesFixa))}</strong></p>}
        </>
      )}
      {escolheTipoDespesa && modoDespesa === "parcelada" && (
        <Field label="Parcelamento" t={t} icon={<Repeat size={14} />}>
          <input type="number" min="2" max="36" value={parcelas} onChange={(e) => setParcelas(e.target.value)} style={inputStyle(t)} />
          <span style={{ fontSize: 12, color: t.textMuted, paddingRight: 4 }}>{Number(parcelas) > 1 ? `${parcelas}x de ${fmtBRL(valor / (Number(parcelas) || 1))}` : "à vista"}</span>
        </Field>
      )}

      {podeRepetir && tipo === "Receita" && (
        <>
          <div style={{ margin: "12px 0 4px" }}>
            <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 8 }}>Recorrência</div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(5, 1fr)", gap: 6 }}>
              {FREQUENCIAS.map((f) => (
                <button key={f} onClick={() => setFrequencia(f)} style={{ padding: "7px 0", borderRadius: 8, border: `1px solid ${frequencia === f ? t.primary : t.border}`, background: frequencia === f ? `${t.primary}18` : "transparent", color: frequencia === f ? t.primary : t.text, fontWeight: 600, fontSize: 11 }}>
                  {f}
                </button>
              ))}
            </div>
          </div>
          {frequencia !== "Única" && (
            <Field label="Quantas vezes repete" t={t} icon={<Repeat size={14} />}>
              <input type="number" min="1" max="60" value={repeticoes} onChange={(e) => setRepeticoes(e.target.value)} style={inputStyle(t)} />
            </Field>
          )}
        </>
      )}

      {tipo === "Receita" && (
        <>
          <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 10, margin: "12px 0" }}>
            <Field label="Conta" t={t} icon={<Wallet size={14} />}>
              <select value={contaId} onChange={(e) => { setContaId(e.target.value); if (e.target.value) setCartaoId(""); }} style={selectStyle(t)}>
                <option value="">Nenhuma</option>
                {contasAtivas.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
              </select>
            </Field>
            <Field label="Cartão" t={t} icon={<CreditCard size={14} />}>
              <select value={cartaoId} onChange={(e) => { setCartaoId(e.target.value); if (e.target.value) setContaId(""); }} style={selectStyle(t)}>
                <option value="">Nenhum</option>
                {cartoesAtivos.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
              </select>
            </Field>
          </div>
          <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px" }}>
            {cartoesAtivos.length === 0 ? "Nenhum cartão cadastrado ainda — " : ""}Selecione apenas uma origem: conta OU cartão.
          </p>
        </>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 10, margin: "0 0 12px" }}>
        <Field label="Categoria" t={t} icon={<Tags size={14} />}>
          <select value={categoriaId} onChange={(e) => trocarCategoria(e.target.value)} style={selectStyle(t)}>
            <option value="" disabled>Selecione a categoria</option>
            {categoriasFiltradas.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
          </select>
        </Field>
        <Field label="Subcategoria" t={t} icon={<Tags size={14} />}>
          <select value={subcategoriaId} onChange={(e) => setSubcategoriaId(e.target.value)} disabled={!categoriaId} style={{ ...selectStyle(t), opacity: categoriaId ? 1 : 0.5 }}>
            <option value="">{categoriaId ? "Sem subcategoria" : "Selecione a categoria"}</option>
            {subcategoriasFiltradas.map((s) => <option key={s.id} value={s.id}>{s.nome}</option>)}
          </select>
        </Field>
      </div>

      {categoriaId && !novaSubAberta && (
        <button type="button" onClick={() => setNovaSubAberta(true)} style={{ display: "flex", alignItems: "center", gap: 5, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600, margin: "-8px 0 12px" }}>
          <Plus size={13} /> Nova subcategoria
        </button>
      )}
      {categoriaId && novaSubAberta && (
        <div style={{ display: "flex", gap: 6, margin: "-8px 0 12px" }}>
          <input value={novaSubNome} onChange={(e) => setNovaSubNome(aplicaCaixa(e.target.value))} placeholder="NOME DA SUBCATEGORIA" style={{ ...inputStyle(t), textTransform: "var(--tt-input)", border: `1px solid ${t.border}`, borderRadius: 8, padding: "8px 10px" }} />
          <button type="button" disabled={!novaSubNome.trim()} onClick={() => { const id = onQuickAddSubcategoria(categoriaId, novaSubNome); setSubcategoriaId(id); setNovaSubNome(""); setNovaSubAberta(false); }} style={{ ...btnPrimary(t), padding: "8px 12px", opacity: novaSubNome.trim() ? 1 : 0.5 }}><Check size={13} /></button>
          <button type="button" onClick={() => { setNovaSubAberta(false); setNovaSubNome(""); }} style={{ ...btnGhost(t), padding: "8px 10px" }}><X size={13} /></button>
        </div>
      )}
      {categoriasFiltradas.length === 0 && (
        <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px" }}>Nenhuma categoria de {tipo.toLowerCase()} cadastrada ainda — crie em “Categorias”.</p>
      )}

      {tipo === "Receita" && (
        <div style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12, color: t.textMuted, margin: "0 0 12px" }}>
          <CalendarClock size={14} /> {dataInclusao ? `Incluída em ${dataBR(dataInclusao)}` : "Data de inclusão não registrada (receita antiga)"}
        </div>
      )}

      <label style={{ display: "flex", alignItems: "center", gap: 9, background: jaPaga ? `${t.primary}15` : t.surfaceAlt, border: `1px solid ${jaPaga ? t.primary : t.border}`, borderRadius: 10, padding: "10px 12px", margin: "4px 0 16px", cursor: "pointer" }}>
        <input type="checkbox" checked={jaPaga} onChange={(e) => setJaPaga(e.target.checked)} style={{ width: 16, height: 16, flexShrink: 0 }} />
        <span style={{ fontSize: 12.5, fontWeight: 600, color: jaPaga ? t.primary : t.text }}>
          {tipo === "Despesa" ? "Essa despesa já foi paga" : "Essa receita já foi recebida"}
        </span>
      </label>

      <button disabled={!valido} onClick={salvar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8, opacity: valido ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
      {dado && <p style={{ fontSize: 11, color: t.textMuted, textAlign: "center", marginTop: 10 }}>Transações não podem ser excluídas — apenas editadas ou canceladas, preservando o histórico.</p>}

      {alertaOrcamento && (
        <ModalShell t={t} title="Atenção ao orçamento" onClose={() => setAlertaOrcamento(null)}>
          <div style={{ display: "flex", justifyContent: "center", marginBottom: 12 }}>
            <div style={{ width: 46, height: 46, borderRadius: "50%", background: `${t.danger}18`, display: "flex", alignItems: "center", justifyContent: "center" }}>
              <AlertTriangle size={22} color={t.danger} />
            </div>
          </div>
          <p style={{ fontSize: 13.5, textAlign: "center", marginBottom: 4 }}>
            {alertaOrcamento.baseMeta != null ? (
              <>Com esse lançamento, <strong>{alertaOrcamento.categoriaNome}</strong> chega a <strong style={{ color: alertaOrcamento.pct > 100 ? t.danger : t.accent }}>{alertaOrcamento.pctReceita.toFixed(0)}%</strong> da receita do mês (meta: {alertaOrcamento.baseMeta}%).</>
            ) : (
              <>Com esse lançamento, você atinge <strong style={{ color: t.danger }}>{alertaOrcamento.pct.toFixed(0)}%</strong> do planejado para <strong>{alertaOrcamento.categoriaNome}</strong> neste mês.</>
            )}
          </p>
          <p style={{ fontSize: 12, color: t.textMuted, textAlign: "center", marginBottom: 18 }}>
            {alertaOrcamento.baseMeta != null
              ? `${fmtBRL(alertaOrcamento.totalComEsse)} de ${fmtBRL(alertaOrcamento.planejado)} (${alertaOrcamento.pct.toFixed(0)}% da meta)`
              : `${fmtBRL(alertaOrcamento.totalComEsse)} de ${fmtBRL(alertaOrcamento.planejado)} planejados`}
          </p>
          <div style={{ display: "flex", gap: 10 }}>
            <button onClick={() => setAlertaOrcamento(null)} style={{ ...btnGhost(t), flex: 1, justifyContent: "center", fontWeight: 600 }}>Voltar e editar</button>
            <button onClick={() => { setAlertaOrcamento(null); onSave(montarPayload()); }} style={{ ...btnPrimary(t), flex: 1, justifyContent: "center" }}>Confirmar mesmo assim</button>
          </div>
        </ModalShell>
      )}
    </ModalShell>
  );
}

function ModalBaixaLote({ t, db, onClose, onConfirmar, origemInicial, contaPadraoInicial, somenteIds }) {
  const [tipo, setTipo] = useState("Despesa");
  const [origem, setOrigem] = useState(origemInicial || ""); // "conta:id" | "cartao:id"
  const [contaPagamentoId, setContaPagamentoId] = useState(contaPadraoInicial || "");
  const [dataBaixa, setDataBaixa] = useState(hojeISO());
  const [selecionadas, setSelecionadas] = useState(() => new Set());
  const [apenasMesAtual, setApenasMesAtual] = useState(true);
  const [estornoCentavos, setEstornoCentavos] = useState(0);
  const [estornoDescricao, setEstornoDescricao] = useState("");
  // Filtro por data de vencimento: conta começa no mês atual; cartão mostra tudo (já tem o filtro de fatura)
  const [dataIni, setDataIni] = useState(() => (origemInicial || "").startsWith("conta:") ? primeiroDiaMesAtualISO() : "");
  const [dataFim, setDataFim] = useState(() => (origemInicial || "").startsWith("conta:") ? ultimoDiaMesAtualISO() : "");

  const contasAtivas = db.contas.filter((c) => c.status === "ativo");
  const cartoesAtivos = (db.cartoes || []).filter((c) => c.status === "ativo");

  // origens que possuem ao menos uma transação pendente do tipo escolhido
  const pendentesPorOrigem = (origemTipo, origemId) => (db.transacoes || [])
    .filter((tx) => tx.tipo === tipo && tx.status === "pendente" && tx.origemTipo === origemTipo && tx.origemId === origemId);

  const origensDisponiveis = [
    ...contasAtivas.filter((c) => pendentesPorOrigem("conta", c.id).length > 0).map((c) => ({ tipo: "conta", id: c.id, nome: c.nomeConta })),
    ...cartoesAtivos.filter((c) => pendentesPorOrigem("cartao", c.id).length > 0).map((c) => ({ tipo: "cartao", id: c.id, nome: c.nome }))
  ];

  const [origemTipoSel, origemIdSel] = origem ? origem.split(":") : [null, null];
  const cartaoSel = origemTipoSel === "cartao" ? cartoesAtivos.find((c) => c.id === origemIdSel) : null;
  const cicloDisponivel = !!(cartaoSel && cartaoSel.diaFechamento);

  const idsRestritos = somenteIds ? new Set(somenteIds) : null;
  const pendentesBase = origem ? pendentesPorOrigem(origemTipoSel, origemIdSel).sort((a, b) => (a.data || "").localeCompare(b.data || "")) : [];
  const baseCiclo = idsRestritos
    ? pendentesBase.filter((tx) => idsRestritos.has(tx.id))
    : (cicloDisponivel && apenasMesAtual)
    ? (() => { const ids = new Set(despesasFaturaAtual(cartaoSel, db.transacoes).map((tx) => tx.id)); return pendentesBase.filter((tx) => ids.has(tx.id)); })()
    : pendentesBase;
  const pendentes = idsRestritos ? baseCiclo : baseCiclo.filter((tx) => (!dataIni || (tx.data && tx.data >= dataIni)) && (!dataFim || (tx.data && tx.data <= dataFim)));
  const foraDoPeriodo = baseCiclo.length - pendentes.length;

  // ao escolher outra origem/tipo, o período volta ao padrão: mês atual para conta, sem limite para cartão
  useEffect(() => {
    if (origemTipoSel === "conta") { setDataIni(primeiroDiaMesAtualISO()); setDataFim(ultimoDiaMesAtualISO()); }
    else { setDataIni(""); setDataFim(""); }
  }, [origem, tipo]);

  // ao trocar de origem, de tipo, ou de filtro de ciclo, reseleciona tudo que está visível na lista
  useEffect(() => {
    setSelecionadas(new Set(pendentes.map((tx) => tx.id)));
    if (origemTipoSel === "conta") setContaPagamentoId(origemIdSel);
    setEstornoCentavos(0); setEstornoDescricao(""); // o estorno vale para a fatura exibida: zera ao trocar cartão/tipo/ciclo
  }, [origem, apenasMesAtual, tipo, dataIni, dataFim]);

  const mudarOrigem = (val) => {
    setOrigem(val);
    setApenasMesAtual(true);
  };

  const alternarSelecao = (id) => {
    setSelecionadas((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id); else next.add(id);
      return next;
    });
  };

  const totalSelecionado = pendentes.filter((tx) => selecionadas.has(tx.id)).reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  // Estorno (desconto na fatura): só para despesas de cartão de crédito
  const aceitaEstorno = tipo === "Despesa" && origemTipoSel === "cartao";
  const estorno = aceitaEstorno ? estornoCentavos / 100 : 0;
  const estornoExcede = estorno > Math.round(totalSelecionado * 100) / 100 + 0.001;
  const aPagar = Math.max(0, Math.round((totalSelecionado - estorno) * 100) / 100);
  const valido = selecionadas.size > 0 && (tipo === "Receita" || contaPagamentoId) && !estornoExcede;

  const confirmar = () => {
    onConfirmar({
      idsSelecionados: Array.from(selecionadas),
      contaPagamentoId: tipo === "Receita" ? (origemTipoSel === "conta" ? origemIdSel : contaPagamentoId) : contaPagamentoId,
      dataBaixa, tipo,
      estorno: estorno > 0 ? { valor: estorno, descricao: estornoDescricao.trim() } : null
    });
  };

  return (
    <ModalShell t={t} title={somenteIds ? "Pagar Despesa" : "Dar Baixa em Lote"} onClose={onClose}>
      {!idsRestritos && (
      <>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 12 }}>
        {["Despesa", "Receita"].map((op) => (
          <button key={op} onClick={() => { setTipo(op); setOrigem(""); setContaPagamentoId(""); }} style={{ padding: "9px 0", borderRadius: 9, border: `1px solid ${tipo === op ? t.primary : t.border}`, background: tipo === op ? `${t.primary}18` : "transparent", color: tipo === op ? t.primary : t.text, fontWeight: 600, fontSize: 13 }}>
            {op}
          </button>
        ))}
      </div>

      <Field label={tipo === "Despesa" ? "Cartão ou conta a quitar" : "Conta a receber"} t={t} icon={tipo === "Despesa" ? <CreditCard size={14} /> : <Wallet size={14} />}>
        <select value={origem} onChange={(e) => mudarOrigem(e.target.value)} style={selectStyle(t)}>
          <option value="">Selecione…</option>
          {origensDisponiveis.map((o) => <option key={`${o.tipo}:${o.id}`} value={`${o.tipo}:${o.id}`}>{o.nome} ({o.tipo === "cartao" ? "cartão" : "conta"})</option>)}
        </select>
      </Field>
      {origem === "" && <EmptyState t={t} text={`Nenhuma origem com ${tipo === "Despesa" ? "despesas" : "receitas"} pendentes encontrada.`} />}
      </>
      )}

      {origem !== "" && (
        <>
          {!idsRestritos && origemTipoSel === "cartao" && (
            cicloDisponivel ? (
              <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12, margin: "-4px 0 10px", cursor: "pointer" }}>
                <input type="checkbox" checked={apenasMesAtual} onChange={(e) => setApenasMesAtual(e.target.checked)} />
                Mostrar apenas a fatura do mês atual
              </label>
            ) : (
              <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px" }}>Cadastre o dia de fechamento desse cartão para filtrar só a fatura do mês atual — por enquanto a lista mostra todas as pendências.</p>
            )
          )}

          {!idsRestritos && (
            <div style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap", margin: "0 0 10px" }}>
              <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: t.textMuted, fontWeight: 600 }}><Calendar size={12} /> Data:</span>
              <InputData value={dataIni} permitirVazio onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIni || "").slice(0, 7)) setDataFim(fimDoMesISO(v)); setDataIni(v); }} onBlurAjuste={() => { if (dataIni && dataFim && dataIni > dataFim) setDataFim(fimDoMesISO(dataIni)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 7px", fontSize: 12, width: "auto", flex: 1, minWidth: 118 }} />
              <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
              <InputData value={dataFim} permitirVazio onCommit={setDataFim} onBlurAjuste={() => { if (dataIni && dataFim && dataFim < dataIni) setDataIni(inicioDoMesISO(dataFim)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 7px", fontSize: 12, width: "auto", flex: 1, minWidth: 118 }} />
              {(dataIni || dataFim) && <button type="button" onClick={() => { setDataIni(""); setDataFim(""); }} style={{ display: "flex", alignItems: "center", gap: 3, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600 }}><X size={12} /> todas</button>}
            </div>
          )}
          {!idsRestritos && foraDoPeriodo > 0 && <p style={{ fontSize: 11, color: t.textMuted, margin: "-4px 0 10px" }}>{foraDoPeriodo} pendência(s) fora desse período não aparecem na lista.</p>}
          {!idsRestritos && pendentes.length === 0 && <p style={{ fontSize: 12, color: t.textMuted, margin: "0 0 10px" }}>Nenhuma pendência nesse período.</p>}

          <div style={{ border: `1px solid ${t.border}`, borderRadius: 10, maxHeight: 220, overflowY: "auto", marginBottom: 12 }}>
            {pendentes.map((tx) => (
              <label key={tx.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 12px", borderBottom: `1px solid ${t.border}`, cursor: "pointer", fontSize: 12.5 }}>
                <input type="checkbox" checked={selecionadas.has(tx.id)} onChange={() => alternarSelecao(tx.id)} />
                <span style={{ flex: 1, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tx.descricao}</span>
                <span className="mono" style={{ color: t.textMuted, fontSize: 11 }}>{dataBR(tx.data)}</span>
                <span className="mono" style={{ fontWeight: 600 }}>{fmtBRL(tx.valor)}</span>
              </label>
            ))}
          </div>

          <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13, fontWeight: 600, marginBottom: 12 }}>
            <span>{selecionadas.size} selecionada(s)</span>
            <span className="mono">{fmtBRL(totalSelecionado)}</span>
          </div>

          {aceitaEstorno && (
            <div style={{ background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 12, padding: "12px 12px 2px", marginBottom: 14 }}>
              <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, marginBottom: 10, display: "flex", alignItems: "center", gap: 6 }}><RotateCcw size={14} /> Estorno (desconto na fatura)</div>
              <Field label="Valor do estorno" t={t} icon={<DollarSign size={14} />}>
                <CurrencyInput centavos={estornoCentavos} onChange={setEstornoCentavos} t={t} placeholder="0,00" />
              </Field>
              <Field label="Descrição do estorno" t={t} icon={<StickyNote size={14} />}>
                <input value={estornoDescricao} onChange={(e) => setEstornoDescricao(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: COMPRA DEVOLVIDA, TARIFA ESTORNADA…" />
              </Field>
              {estornoExcede && <p style={{ fontSize: 11.5, color: t.danger, margin: "-4px 0 10px" }}>O estorno não pode ser maior que o total selecionado ({fmtBRL(totalSelecionado)}).</p>}
              {estorno > 0 && !estornoExcede && (
                <div style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 12.5, margin: "-2px 0 12px" }}>
                  <div style={{ display: "flex", justifyContent: "space-between", color: t.textMuted }}><span>Total da fatura</span><span className="mono">{fmtBRL(totalSelecionado)}</span></div>
                  <div style={{ display: "flex", justifyContent: "space-between", color: "#1BAF7A" }}><span>Estorno</span><span className="mono">− {fmtBRL(estorno)}</span></div>
                  <div style={{ display: "flex", justifyContent: "space-between", fontWeight: 700, borderTop: `1px solid ${t.border}`, paddingTop: 5 }}><span>A pagar (debitado da conta)</span><span className="mono">{fmtBRL(aPagar)}</span></div>
                </div>
              )}
            </div>
          )}

          {tipo === "Despesa" && (
            <Field label="Conta para débito" t={t} icon={<Wallet size={14} />}>
              <select value={contaPagamentoId} onChange={(e) => setContaPagamentoId(e.target.value)} style={selectStyle(t)}>
                <option value="">Selecione…</option>
                {contasAtivas.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
              </select>
            </Field>
          )}

          <Field label={tipo === "Despesa" ? "Data do pagamento" : "Data do recebimento"} t={t} icon={<Calendar size={14} />}>
            <input type="date" value={dataBaixa} onChange={(e) => setDataBaixa(e.target.value)} style={inputStyle(t)} />
          </Field>

          <button disabled={!valido} onClick={confirmar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8, opacity: valido ? 1 : 0.6 }}>
            <Check size={15} /> {tipo === "Despesa" ? "Pagar" : "Receber"} {selecionadas.size > 0 ? fmtBRL(aceitaEstorno ? aPagar : totalSelecionado) : ""}
          </button>
        </>
      )}
    </ModalShell>
  );
}

/* ============================================================
   PLANEJAMENTO (Planejado x Realizado)
   ============================================================ */
/* Formata % no padrão brasileiro: 30 → "30", 12.5 → "12,5" */
const fmtPct = (n) => (Math.round((Number(n) || 0) * 10) / 10).toLocaleString("pt-BR", { maximumFractionDigits: 1 });
const parsePct = (s) => {
  if (s === undefined || s === null || String(s).trim() === "") return null;
  const n = Number(String(s).replace(",", "."));
  return Number.isFinite(n) ? Math.max(0, Math.min(100, n)) : null;
};
function PercentInput({ t, value, onChange, placeholder, width = 70 }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 4, background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, padding: "0 10px", width, boxSizing: "border-box" }}>
      <style>{`.pct-in::placeholder{color:${t.textMuted};opacity:.55}`}</style>
      <input className="pct-in" inputMode="decimal" value={value} placeholder={placeholder}
        onChange={(e) => onChange(e.target.value.replace(/[^0-9,.]/g, "").slice(0, 5))}
        style={{ ...inputStyle(t), padding: "8px 0", fontSize: 13.5, textAlign: "right", fontFamily: "inherit" }} />
      <span style={{ color: t.textMuted, fontSize: 12.5, fontWeight: 600 }}>%</span>
    </div>
  );
}

const PlanejamentoView = React.memo(function PlanejamentoView({ t, db, onChange }) {
  const hoje = new Date();
  const [mesSel, setMesSel] = useState(hoje.getMonth());
  const [anoSel, setAnoSel] = useState(hoje.getFullYear());
  const [editando, setEditando] = useState(null); // categoriaId em edição
  const [modoRascunho, setModoRascunho] = useState("fixo"); // fixo | variavel
  const [rascunhoPct, setRascunhoPct] = useState(""); // % (texto) do modo fixo
  const [anoEdicao, setAnoEdicao] = useState(hoje.getFullYear()); // ano navegado dentro da grade de meses (modo variável)
  const [rascunhoPctMes, setRascunhoPctMes] = useState({}); // { "YYYY-MM": "30" }

  const categoriasDespesa = ordenarPorNome(db.categorias.filter((c) => c.tipo === "Despesa" && c.status === "ativo"));
  const receitaMesSel = receitaDoMes(db.transacoes, anoSel, mesSel);

  const realizadoPorCategoria = (categoriaId) => (db.transacoes || [])
    .filter((tx) => tx.tipo === "Despesa" && tx.status !== "cancelado" && tx.categoriaId === categoriaId && !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura))
    .filter((tx) => { if (!tx.data) return false; const [y, m] = tx.data.split("-").map(Number); return y === anoSel && (m - 1) === mesSel; })
    .reduce((s, tx) => s + (Number(tx.valor) || 0), 0);

  const orcamentoDaCategoria = (categoriaId) => (db.orcamentos || []).find((x) => x.categoriaId === categoriaId && x.status === "ativo");
  // Mesma regra usada no Dashboard, no alerta da Nova Transação e no Analista
  const metaDaCategoria = (categoriaId) => metaEfetivaCategoria(db, categoriaId, anoSel, mesSel, receitaMesSel);

  const abrirEdicao = (categoriaId) => {
    const o = orcamentoDaCategoria(categoriaId);
    const ehPct = o?.unidade === "percentual";
    const meta = metaDaCategoria(categoriaId);
    setModoRascunho(ehPct && o.modo === "variavel" ? "variavel" : "fixo");
    const base = ehPct && o.pctPlanejado != null ? o.pctPlanejado : (meta && meta.origem !== "valor" ? meta.pct : "");
    setRascunhoPct(base === "" || base == null ? "" : fmtPct(base));
    const porMes = {};
    if (ehPct) Object.entries(o.pctPorMes || {}).forEach(([k, v]) => { if (v !== null && v !== undefined && v !== "") porMes[k] = fmtPct(v); });
    setRascunhoPctMes(porMes);
    setAnoEdicao(anoSel);
    setEditando(categoriaId);
  };

  const salvarPlanejado = (categoriaId) => {
    const existente = orcamentoDaCategoria(categoriaId);
    const catNome = db.categorias.find((c) => c.id === categoriaId)?.nome || "";
    const pctPlanejado = parsePct(rascunhoPct);
    const pctPorMes = {};
    if (modoRascunho === "variavel") Object.entries(rascunhoPctMes).forEach(([k, v]) => { const n = parsePct(v); if (n != null) pctPorMes[k] = n; });
    const campos = { unidade: "percentual", modo: modoRascunho, pctPlanejado, pctPorMes };
    const detalhe = modoRascunho === "variavel"
      ? `${catNome} (variável) → meta % mês a mês atualizada`
      : `${catNome} (fixo) → ${pctPlanejado != null ? fmtPct(pctPlanejado) : "—"}% da receita/mês`;
    let next = { ...db };
    if (existente) {
      next.orcamentos = db.orcamentos.map((o) => o.id === existente.id ? { ...o, ...campos } : o);
      onChange(next, { tipoOperacao: "edição", entidade: "Orçamento", entidadeId: existente.id, detalhe });
    } else {
      const novo = { id: uid(), categoriaId, valorPlanejado: 0, valoresPorMes: {}, status: "ativo", ...campos };
      next.orcamentos = [...(db.orcamentos || []), novo];
      onChange(next, { tipoOperacao: "criação", entidade: "Orçamento", entidadeId: novo.id, detalhe });
    }
    setEditando(null);
  };

  const metasPorCategoria = categoriasDespesa.map((c) => ({ c, meta: metaDaCategoria(c.id), realizado: realizadoPorCategoria(c.id) }));
  const totalPlanejado = metasPorCategoria.reduce((s, x) => s + (x.meta?.planejado || 0), 0);
  const totalRealizado = metasPorCategoria.reduce((s, x) => s + x.realizado, 0);
  const somaPct = metasPorCategoria.reduce((s, x) => s + (x.meta && x.meta.origem !== "valor" ? x.meta.pct : 0), 0);

  const cardResumo = (rotulo, valor, cor, sub) => (
    <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "16px 18px", boxShadow: t.shadow }}>
      <div style={{ fontSize: 12.5, color: t.textMuted, fontWeight: 600, marginBottom: 8 }}>{rotulo}</div>
      <div className="mono" style={{ fontSize: 21, fontWeight: 600, color: cor || t.text }}>{valor}</div>
      {sub && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 4 }}>{sub}</div>}
    </div>
  );

  return (
    <div>
      <div style={{ display: "flex", alignItems: "center", gap: 6, background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, padding: 4, boxShadow: t.shadow, width: "fit-content", marginBottom: 16 }}>
        <select value={mesSel} onChange={(e) => setMesSel(Number(e.target.value))} style={{ ...selectStyle(t), border: "none", padding: "6px 8px", fontWeight: 600, fontSize: 13, minWidth: 118, flex: "none" }}>
          {MESES_LONGOS.map((m, i) => <option key={m} value={i}>{m}</option>)}
        </select>
        <div style={{ width: 1, height: 18, background: t.border }} />
        <select value={anoSel} onChange={(e) => setAnoSel(Number(e.target.value))} style={{ ...selectStyle(t), border: "none", padding: "6px 8px", fontWeight: 600, fontSize: 13, minWidth: 66, flex: "none" }}>
          {Array.from({ length: 6 }, (_, i) => hoje.getFullYear() - 3 + i).map((a) => <option key={a} value={a}>{a}</option>)}
        </select>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(190px, 1fr))", gap: 14, marginBottom: 14 }}>
        {cardResumo(`Receita (${MESES_LONGOS[mesSel]})`, fmtBRL(receitaMesSel), t.primary, "base de cálculo das metas")}
        {cardResumo("Planejado", fmtBRL(totalPlanejado), null, `${fmtPct(somaPct)}% da receita`)}
        {cardResumo("Realizado", fmtBRL(totalRealizado), totalRealizado > totalPlanejado && totalPlanejado > 0 ? t.danger : null, receitaMesSel > 0 ? `${fmtPct((totalRealizado / receitaMesSel) * 100)}% da receita` : null)}
        {cardResumo("Diferença", fmtBRL(totalPlanejado - totalRealizado), totalPlanejado - totalRealizado < 0 ? t.danger : t.primary)}
      </div>

      {somaPct > 100.05 && (
        <div style={{ display: "flex", alignItems: "center", gap: 8, background: `${t.danger}10`, border: `1px solid ${t.danger}40`, color: t.danger, borderRadius: 10, padding: "9px 12px", fontSize: 12.5, fontWeight: 600, marginBottom: 14 }}>
          <AlertTriangle size={14} /> As metas somam {fmtPct(somaPct)}% da receita — mais do que 100%.
        </div>
      )}
      {receitaMesSel <= 0 && (
        <div style={{ display: "flex", alignItems: "center", gap: 8, background: t.surfaceAlt, border: `1px solid ${t.border}`, color: t.textMuted, borderRadius: 10, padding: "9px 12px", fontSize: 12.5, marginBottom: 14 }}>
          <AlertTriangle size={14} /> Sem receita lançada em {MESES_LONGOS[mesSel]} — lance uma receita para calcular o valor das metas.
        </div>
      )}

      {categoriasDespesa.length === 0 ? (
        <EmptyState t={t} text="Cadastre categorias de despesa em “Categorias” para definir o planejamento mensal." />
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          {metasPorCategoria.map(({ c, meta, realizado }) => {
            const planejado = meta?.planejado || 0;
            const ehInvest = normalizarNomeCategoria(c.nome) === "INVESTIMENTOS";
            const pct = planejado > 0 ? Math.min(100, Math.round((realizado / planejado) * 100)) : (realizado > 0 ? 100 : 0);
            const estourou = !ehInvest && planejado > 0 && realizado > planejado;
            const orc = orcamentoDaCategoria(c.id);
            const ehVariavel = orc?.unidade === "percentual" && orc.modo === "variavel";
            const selo = !meta ? null
              : meta.origem === "definida" ? (ehVariavel ? "META VARIÁVEL" : "META FIXA")
              : meta.origem === "padrao" ? "META PADRÃO" : "EM R$ (ANTIGO)";
            const pctRealizado = receitaMesSel > 0 ? (realizado / receitaMesSel) * 100 : null;
            return (
              <div key={c.id} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 16, boxShadow: t.shadow }}>
                <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10, flexWrap: "wrap", gap: 8 }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                    <span style={{ width: 10, height: 10, borderRadius: 3, background: c.cor }} />
                    <span style={{ fontWeight: 600, fontSize: 13.5 }}>{c.nome}</span>
                    {meta && meta.pct != null && meta.origem !== "valor" && (
                      <span className="mono" style={{ fontSize: 12, fontWeight: 700, color: t.primary, background: `${t.primary}14`, padding: "2px 8px", borderRadius: 6 }}>{fmtPct(meta.pct)}% da receita</span>
                    )}
                    {selo && <span style={{ fontSize: 10, fontWeight: 600, color: t.textMuted, background: t.surfaceAlt, padding: "2px 7px", borderRadius: 5 }}>{selo}</span>}
                  </div>
                  {editando !== c.id && (
                    <button onClick={() => abrirEdicao(c.id)} style={{ display: "flex", alignItems: "center", gap: 6, background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600 }}>
                      <Pencil size={12} /> {meta?.origem === "definida" ? "Editar meta" : "Definir meta %"}
                    </button>
                  )}
                </div>

                {editando === c.id && (() => {
                  const pctFixoNum = parsePct(rascunhoPct);
                  return (
                    <div style={{ background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 12, padding: 14, marginBottom: 12 }}>
                      <div style={{ display: "flex", gap: 16, marginBottom: 12, flexWrap: "wrap" }}>
                        <label style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                          <input type="radio" checked={modoRascunho === "fixo"} onChange={() => setModoRascunho("fixo")} />
                          Meta fixa <span style={{ fontWeight: 400, color: t.textMuted }}>(mesmo % todo mês)</span>
                        </label>
                        <label style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                          <input type="radio" checked={modoRascunho === "variavel"} onChange={() => setModoRascunho("variavel")} />
                          Meta variável <span style={{ fontWeight: 400, color: t.textMuted }}>(% por mês)</span>
                        </label>
                      </div>

                      {modoRascunho === "fixo" ? (
                        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
                          <PercentInput t={t} value={rascunhoPct} onChange={setRascunhoPct} placeholder="0" width={90} />
                          <span style={{ fontSize: 12.5, color: t.textMuted }}>
                            da receita de {MESES_LONGOS[mesSel]} ({fmtBRL(receitaMesSel)}) ={" "}
                            <strong className="mono" style={{ color: t.text }}>{fmtBRL(pctFixoNum != null ? receitaMesSel * pctFixoNum / 100 : 0)}</strong>
                          </span>
                        </div>
                      ) : (
                        <div>
                          <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12, flexWrap: "wrap" }}>
                            <span style={{ fontSize: 12, color: t.textMuted }}>Meses em branco usam</span>
                            <PercentInput t={t} value={rascunhoPct} onChange={setRascunhoPct} placeholder="0" width={80} />
                          </div>
                          <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 14, marginBottom: 10 }}>
                            <IconBtn t={t} title="Ano anterior" onClick={() => setAnoEdicao((a) => a - 1)}><ChevronLeft size={14} /></IconBtn>
                            <span style={{ fontWeight: 700, fontSize: 14 }}>{anoEdicao}</span>
                            <IconBtn t={t} title="Próximo ano" onClick={() => setAnoEdicao((a) => a + 1)}><ChevronRight size={14} /></IconBtn>
                          </div>
                          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(118px, 1fr))", gap: 8 }}>
                            {MESES_LONGOS.map((nomeMes, i) => {
                              const chave = `${anoEdicao}-${String(i + 1).padStart(2, "0")}`;
                              const receitaM = receitaDoMes(db.transacoes, anoEdicao, i);
                              const pctM = parsePct(rascunhoPctMes[chave]) ?? pctFixoNum;
                              return (
                                <div key={chave} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, padding: "9px 10px" }}>
                                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 6 }}>
                                    <span style={{ fontSize: 11.5, fontWeight: 700 }}>{nomeMes.slice(0, 3)}/{String(anoEdicao).slice(2)}</span>
                                    <span className="mono" style={{ fontSize: 10.5, color: t.textMuted }} title="Receita do mês">{fmtBRL(receitaM)}</span>
                                  </div>
                                  <PercentInput t={t} value={rascunhoPctMes[chave] ?? ""} placeholder={pctFixoNum != null ? fmtPct(pctFixoNum) : "0"}
                                    onChange={(v) => setRascunhoPctMes((prev) => ({ ...prev, [chave]: v }))} width="100%" />
                                  <div className="mono" style={{ fontSize: 11, color: receitaM > 0 ? t.text : t.textMuted, marginTop: 5, textAlign: "right" }}>
                                    = {receitaM > 0 && pctM != null ? fmtBRL(receitaM * pctM / 100) : "sem receita"}
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      )}
                      <div style={{ display: "flex", gap: 8, justifyContent: "flex-end", marginTop: 12 }}>
                        <button onClick={() => setEditando(null)} style={{ ...btnGhost(t), fontWeight: 600 }}><X size={13} /> Cancelar</button>
                        <button onClick={() => salvarPlanejado(c.id)} style={btnPrimary(t)}><Check size={13} /> Salvar meta</button>
                      </div>
                    </div>
                  );
                })()}

                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5, marginBottom: 6, gap: 8, flexWrap: "wrap" }}>
                  <span className="mono" style={{ color: t.textMuted }}>Realizado: {fmtBRL(realizado)}{pctRealizado != null ? ` (${fmtPct(pctRealizado)}%)` : ""}</span>
                  <span className="mono" style={{ color: t.textMuted }}>Planejado: {fmtBRL(planejado)}</span>
                </div>
                <div style={{ height: 8, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden" }}>
                  <div style={{ height: "100%", width: `${pct}%`, background: estourou ? t.danger : t.primary, borderRadius: 6, transition: "width .3s" }} />
                </div>
                {estourou && <div style={{ fontSize: 11, color: t.danger, marginTop: 6 }}>Meta estourada em {fmtBRL(realizado - planejado)}</div>}
                {ehInvest && planejado > 0 && realizado >= planejado && <div style={{ fontSize: 11, color: t.primary, marginTop: 6 }}>Meta de investimento atingida</div>}
                {meta?.origem === "valor" && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 6 }}>Planejamento antigo em R$ — clique em “Definir meta %” para passar a usar % da receita.</div>}
                {!meta && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 6 }}>Sem meta definida.</div>}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
});

const PALETA_METAS = ["#2a78d6", "#e08a1e", "#2e9e6b", "#7c5cc4", "#c4455d", "#1ba3b3", "#b8862e", "#6b7280"];
const anoDaMeta = (m) => (m.dataAlvo ? Number(String(m.dataAlvo).slice(0, 4)) : new Date().getFullYear());
const metaConcluida = (m) => (Number(m.valorAlvo) || 0) > 0 && Math.round(saldoMeta(m) * 100) >= Math.round((Number(m.valorAlvo) || 0) * 100); // compara em centavos
const metaEmAndamento = (m) => m.status !== "inativo" && !metaConcluida(m);
const ehTransferencia = (mv) => !!mv.transferencia;
const tickCompacto = (v) => (v >= 1000 ? `${(v / 1000).toFixed(v % 1000 ? 1 : 0)}k` : String(v));
const tooltipBox = (t) => ({ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text });

/* ============================================================
   METAS
   ============================================================ */
const MetasView = React.memo(function MetasView({ t, db, onChange }) {
  const [modal, setModal] = useState(null); // null | {} nova | {dado} editar | {dado, duplicando:true}
  const [metaAbertaId, setMetaAbertaId] = useState(null);
  const hoje = new Date();
  const [modoPeriodo, setModoPeriodo] = useState("mes"); // mes | personalizado
  const [mesResumo, setMesResumo] = useState(hoje.getMonth());
  const [anoResumo, setAnoResumo] = useState(hoje.getFullYear());
  const [dataIniResumo, setDataIniResumo] = useState("");
  const [dataFimResumo, setDataFimResumo] = useState("");
  const [anoFiltro, setAnoFiltro] = useState(hoje.getFullYear()); // número ou "todos"
  const [situacaoFiltro, setSituacaoFiltro] = useState("andamento"); // andamento | concluidas | inativas | todas
  const [metaFiltroId, setMetaFiltroId] = useState("");
  const [transferindo, setTransferindo] = useState(null); // meta de origem

  const metas = db.metas || [];
  const metaAberta = metas.find((m) => m.id === metaAbertaId);

  /* Uma despesa pendente por mês; a última leva o centavo que sobra da divisão para fechar no total. */
  const montarDespesasMeta = (meta, lanc) => {
    const grupoId = uid();
    const base = Math.floor(lanc.totalCentavos / lanc.meses);
    const [a0, m0] = lanc.inicio.split("-").map(Number);
    return Array.from({ length: lanc.meses }, (_, i) => {
      const d = new Date(a0, m0 - 1 + i, 1);
      const dia = Math.min(lanc.dia, new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate());
      const cents = i === lanc.meses - 1 ? lanc.totalCentavos - base * (lanc.meses - 1) : base;
      return {
        id: uid(), tipo: "Despesa", descricao: `${aplicaCaixa(`Meta ${meta.nome}`)} (${i + 1}/${lanc.meses})`, valor: cents / 100,
        data: `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(dia).padStart(2, "0")}`,
        origemTipo: "conta", origemId: lanc.contaId, categoriaId: lanc.categoriaId, subcategoriaId: lanc.subcategoriaId,
        parcelaAtual: i + 1, parcelaTotal: lanc.meses, grupoParcelamento: grupoId, metaId: meta.id,
        dataInclusao: null, dataRecebimento: null, status: "pendente", dataBaixa: null, contaPagamentoId: null
      };
    });
  };

  const salvarMeta = (dados, lanc) => {
    let next = { ...db };
    if (dados.id) {
      const antiga = next.metas.find((m) => m.id === dados.id);
      next.metas = next.metas.map((m) => m.id === dados.id ? { ...m, ...dados } : m);
      let extraEd = "";
      const mudouValor = antiga && Math.round((Number(antiga.valorAlvo) || 0) * 100) !== Math.round((Number(dados.valorAlvo) || 0) * 100);
      const mudouNome = antiga && (antiga.nome || "") !== (dados.nome || "");
      const despMeta = (next.transacoes || []).filter((x) => x.metaId === dados.id && x.status !== "cancelado");
      const temDesp = despMeta.length > 0;
      // despesas que ficaram desencontradas do valor da meta (ex.: valor editado antes desta correção): salvar a meta de novo acerta
      const somaDesp = Math.round(despMeta.reduce((t0, x) => t0 + (Number(x.valor) || 0), 0) * 100);
      const desencontrada = temDesp && despMeta.some((x) => x.status === "pendente") && somaDesp !== Math.round(((Number(dados.valorAlvo) || 0) - saldoExternoMeta(antiga || {})) * 100);
      if (temDesp && (mudouValor || mudouNome || desencontrada)) {
        // as despesas pendentes lançadas pela meta acompanham o novo valor (e o novo nome); as já pagas ficam como estão
        let d2 = { ...next };
        if (mudouValor || desencontrada) d2 = reajustarDespesasMeta(d2, dados.id);
        if (mudouNome) d2.transacoes = d2.transacoes.map((x) => (x.metaId === dados.id && x.status === "pendente")
          ? { ...x, descricao: String(x.descricao || "").replace(/^META .*?(?= \(\d+\/\d+\)$)/i, aplicaCaixa(`Meta ${dados.nome}`)) } : x);
        next = d2;
        extraEd = " — despesas pendentes da meta atualizadas";
      }
      if (lanc && !temDesp) {
        const novas = montarDespesasMeta({ id: dados.id, nome: dados.nome }, lanc);
        next.transacoes = [...(next.transacoes || []), ...novas];
        extraEd = ` — ${novas.length} despesa(s) mensal(is) lançada(s)`;
      }
      onChange(next, { tipoOperacao: "edição", entidade: "Meta", entidadeId: dados.id, detalhe: dados.nome + extraEd });
    } else {
      const novo = { ...dados, id: uid(), status: "ativo", movimentos: [] };
      next.metas = [...next.metas, novo];
      let extra = "";
      if (lanc) {
        const novas = montarDespesasMeta(novo, lanc);
        next.transacoes = [...(next.transacoes || []), ...novas];
        extra = ` — ${novas.length} despesa(s) mensal(is) lançada(s)`;
      }
      onChange(next, { tipoOperacao: "criação", entidade: "Meta", entidadeId: novo.id, detalhe: (modal?.duplicando ? `${novo.nome} (duplicada)` : novo.nome) + extra });
    }
    setModal(null);
  };

  /* Duplicar: abre o formulário já preenchido (nome, valor, imagem) com as datas avançadas 1 ano; sem histórico. */
  const duplicarMeta = (meta) => {
    const maisUmAno = (iso) => (iso ? addMonthsISO(iso, 12) : null);
    const pa = /^(\d{4})-(\d{2})$/.exec(meta.primeiroAporte || "");
    setModal({
      duplicando: true,
      dado: {
        nome: meta.nome, valorAlvo: meta.valorAlvo, imagem: meta.imagem || null,
        dataAlvo: maisUmAno(meta.dataAlvo), primeiroAporte: pa ? `${Number(pa[1]) + 1}-${pa[2]}` : null, movimentos: []
      }
    });
  };

  const alternarStatus = (meta) => {
    const novoStatus = meta.status === "ativo" ? "inativo" : "ativo";
    const next = { ...db, metas: db.metas.map((m) => m.id === meta.id ? { ...m, status: novoStatus } : m) };
    onChange(next, { tipoOperacao: "edição", entidade: "Meta", entidadeId: meta.id, detalhe: `${meta.nome} → ${novoStatus}` });
  };

  const registrarMovimento = (metaId, mov) => {
    const metaAlvo = db.metas.find((m) => m.id === metaId);
    const novoMov = { id: uid(), tipo: mov.tipo, valor: mov.valor, data: mov.data, criadoEm: nowISO() };
    const next = { ...db, metas: db.metas.map((m) => m.id === metaId ? { ...m, movimentos: [novoMov, ...(m.movimentos || [])] } : m) };
    onChange(next, { tipoOperacao: "criação", entidade: mov.tipo === "aporte" ? "Aporte em meta" : "Retirada de meta", entidadeId: novoMov.id, detalhe: `${metaAlvo?.nome || ""}: ${fmtBRL(mov.valor)}` });
  };

  /* Excluir uma ponta de transferência exclui as duas (origem e destino), para os saldos não ficarem desencontrados. */
  const excluirMovimentoMeta = (metaId, movimento) => {
    const metaAlvo = db.metas.find((m) => m.id === metaId);
    const tid = movimento.transferencia?.id;
    const next = { ...db, metas: db.metas.map((m) => ({
      ...m,
      movimentos: (m.movimentos || []).filter((mv) => tid ? mv.transferencia?.id !== tid : mv.id !== movimento.id)
    })),
      // aporte que veio do pagamento de uma despesa da meta: desvincula a despesa para o aporte não voltar sozinho
      transacoes: movimento.txId ? (db.transacoes || []).map((x) => x.id === movimento.txId ? { ...x, metaId: undefined } : x) : db.transacoes };
    onChange(next, {
      tipoOperacao: "exclusão",
      entidade: tid ? "Transferência entre metas" : (movimento.tipo === "aporte" ? "Aporte em meta" : "Retirada de meta"),
      entidadeId: movimento.id,
      detalhe: tid
        ? `${movimento.transferencia.deNome} → ${movimento.transferencia.paraNome}: ${fmtBRL(movimento.valor)} (excluída permanentemente)`
        : `${metaAlvo?.nome || ""}: ${fmtBRL(movimento.valor)} (excluído permanentemente)`
    });
  };

  const transferirSaldo = (origemId, destinoId, valor, data, obs) => {
    const o = db.metas.find((m) => m.id === origemId);
    const d = db.metas.find((m) => m.id === destinoId);
    if (!o || !d) return;
    const info = { id: uid(), deId: o.id, deNome: o.nome, paraId: d.id, paraNome: d.nome };
    const agora = nowISO();
    const sai = { id: uid(), tipo: "retirada", valor, data, criadoEm: agora, obs: obs || "", transferencia: info };
    const entra = { id: uid(), tipo: "aporte", valor, data, criadoEm: agora, obs: obs || "", transferencia: info };
    const next = { ...db, metas: db.metas.map((m) => m.id === o.id ? { ...m, movimentos: [sai, ...(m.movimentos || [])] } : m.id === d.id ? { ...m, movimentos: [entra, ...(m.movimentos || [])] } : m) };
    onChange(next, { tipoOperacao: "criação", entidade: "Transferência entre metas", entidadeId: info.id, detalhe: `${o.nome} → ${d.nome}: ${fmtBRL(valor)}` });
    setTransferindo(null);
  };

  /* Saldo real da caixinha (extrato do banco): um registro por data; registrar de novo na mesma data corrige. */
  const registrarSaldoMeta = (metaId, { data, saldo }) => {
    const metaAlvo = db.metas.find((m) => m.id === metaId);
    const novo = { id: uid(), data, saldo, criadoEm: nowISO() };
    const next = { ...db, metas: db.metas.map((m) => m.id === metaId ? { ...m, registros: [novo, ...(m.registros || []).filter((r) => r.data !== data)] } : m) };
    onChange(next, { tipoOperacao: "criação", entidade: "Saldo da caixinha (meta)", entidadeId: novo.id, detalhe: `${metaAlvo?.nome || ""}: ${fmtBRL(saldo)} em ${dataBR(data)}` });
  };
  const excluirRegistroSaldoMeta = (metaId, registro) => {
    const metaAlvo = db.metas.find((m) => m.id === metaId);
    const next = { ...db, metas: db.metas.map((m) => m.id === metaId ? { ...m, registros: (m.registros || []).filter((r) => r.id !== registro.id) } : m) };
    onChange(next, { tipoOperacao: "exclusão", entidade: "Saldo da caixinha (meta)", entidadeId: registro.id, detalhe: `${metaAlvo?.nome || ""}: ${fmtBRL(registro.saldo)} em ${dataBR(registro.data)} (excluído)` });
  };

  if (metaAberta) {
    return (
      <>
        <MetaDetalhe
          t={t} meta={metaAberta} permiteDeletar={!!db.permiteDeletarMovimentacoes}
          onVoltar={() => setMetaAbertaId(null)}
          onRegistrarMovimento={(mov) => registrarMovimento(metaAberta.id, mov)}
          onExcluirMovimento={(mov) => excluirMovimentoMeta(metaAberta.id, mov)}
          onRegistrarSaldo={(r) => registrarSaldoMeta(metaAberta.id, r)}
          onExcluirRegistroSaldo={(r) => excluirRegistroSaldoMeta(metaAberta.id, r)}
          onEditar={() => setModal({ dado: metaAberta })}
          onDuplicar={() => duplicarMeta(metaAberta)}
          onTransferir={() => setTransferindo(metaAberta)}
          onAlternarStatus={() => alternarStatus(metaAberta)}
        />
        {modal && <ModalMeta t={t} db={db} dado={modal.dado} duplicando={modal.duplicando} onClose={() => setModal(null)} onSave={salvarMeta} />}
        {transferindo && <ModalTransferirMeta t={t} origem={transferindo} metas={metas} onClose={() => setTransferindo(null)} onConfirmar={(d, v, dt, ob) => transferirSaldo(transferindo.id, d, v, dt, ob)} />}
      </>
    );
  }

  /* ---------- Filtros ---------- */
  const anosDisponiveis = Array.from(new Set([...metas.map(anoDaMeta), hoje.getFullYear(), hoje.getFullYear() + 1])).sort((a, b) => a - b);
  const anoGraficos = anoFiltro === "todos" ? hoje.getFullYear() : anoFiltro;
  const noAno = (m) => anoFiltro === "todos" || anoDaMeta(m) === anoFiltro;
  /* Filtro de ano: meta EM ANDAMENTO aparece se já tinha começado (1º aporte) até o ano escolhido e termina nele ou depois;
     concluída e inativa só aparecem no ano em que terminam. */
  const anoInicioMeta = (m) => { const pa = /^(\d{4})-/.exec(m.primeiroAporte || ""); return pa ? Number(pa[1]) : null; };
  const noFiltroAno = (m) => anoFiltro === "todos" || (metaEmAndamento(m)
    ? ((!m.dataAlvo || anoDaMeta(m) >= anoFiltro) && (anoInicioMeta(m) === null || anoInicioMeta(m) <= anoFiltro))
    : anoDaMeta(m) === anoFiltro);

  // Gráfico "Grau de compromisso": só as metas ativas que se concluem no ano escolhido
  const metasAtivas = metas.filter((m) => m.status !== "inativo" && noAno(m));
  const totalAlvo = metasAtivas.reduce((s, m) => s + (Number(m.valorAlvo) || 0), 0);
  const totalSaldo = metasAtivas.reduce((s, m) => s + Math.min(saldoMeta(m), Number(m.valorAlvo) || 0), 0);
  const grauCompromisso = totalAlvo > 0 ? Math.round((totalSaldo / totalAlvo) * 100) : 0;
  const valorAAtingir = Math.max(0, totalAlvo - totalSaldo);

  // Grau de compromisso das metas em andamento (qualquer ano de término)
  const metasAndGrau = metas.filter((m) => metaEmAndamento(m) && noFiltroAno(m));
  const andAlvo = metasAndGrau.reduce((s, m) => s + (Number(m.valorAlvo) || 0), 0);
  const andSaldo = metasAndGrau.reduce((s, m) => s + Math.min(saldoMeta(m), Number(m.valorAlvo) || 0), 0);
  const grauAndamento = andAlvo > 0 ? Math.round((andSaldo / andAlvo) * 100) : 0;
  const andFalta = Math.max(0, andAlvo - andSaldo);

  const metasListadas = metas.filter((m) => {
    if (!noFiltroAno(m)) return false;
    if (metaFiltroId && m.id !== metaFiltroId) return false;
    if (situacaoFiltro === "andamento") return metaEmAndamento(m);
    if (situacaoFiltro === "concluidas") return m.status !== "inativo" && metaConcluida(m);
    if (situacaoFiltro === "inativas") return m.status === "inativo";
    return true;
  });
  const opcoesMeta = metas.filter(noFiltroAno).slice().sort((a, b) => (a.nome || "").localeCompare(b.nome || "", "pt-BR"));

  /* ---------- Resumo de aportes por período (filtra por meta; transferências não são dinheiro novo) ---------- */
  const ultimoDiaMes = (ano, mes) => new Date(ano, mes + 1, 0).getDate();
  const periodoInicio = modoPeriodo === "mes" ? `${anoResumo}-${String(mesResumo + 1).padStart(2, "0")}-01` : dataIniResumo;
  const periodoFim = modoPeriodo === "mes" ? `${anoResumo}-${String(mesResumo + 1).padStart(2, "0")}-${String(ultimoDiaMes(anoResumo, mesResumo)).padStart(2, "0")}` : dataFimResumo;

  const somaMovimentosPeriodo = (meta, tipo) => (meta.movimentos || [])
    .filter((mv) => mv.tipo === tipo && !ehTransferencia(mv))
    .filter((mv) => (!periodoInicio || mv.data >= periodoInicio) && (!periodoFim || mv.data <= periodoFim))
    .reduce((s, mv) => s + (Number(mv.valor) || 0), 0);

  const resumoPeriodo = metas
    .filter((m) => !metaFiltroId || m.id === metaFiltroId)
    .map((m) => {
      const aportado = somaMovimentosPeriodo(m, "aporte");
      const retirado = somaMovimentosPeriodo(m, "retirada");
      return { id: m.id, nome: m.nome, aportado, retirado, liquido: aportado - retirado };
    })
    .filter((r) => r.aportado > 0 || r.retirado > 0);
  const totalAportadoPeriodo = resumoPeriodo.reduce((s, r) => s + r.aportado, 0);
  const totalRetiradoPeriodo = resumoPeriodo.reduce((s, r) => s + r.retirado, 0);

  /* ---------- Comprometimento do MÊS: todas as metas em andamento (com data alvo) ---------- */
  const mesAtualIdx = hoje.getMonth();
  const anoAtualNum = hoje.getFullYear();
  const prefixoMesAtual = `${anoAtualNum}-${String(mesAtualIdx + 1).padStart(2, "0")}`;
  // só entram as metas cujo 1º aporte já chegou (mês atual ou antes): meta com início em mês futuro não pesa neste mês
  const jaIniciouNoMes = (m) => !m.primeiroAporte || String(m.primeiroAporte).slice(0, 7) <= prefixoMesAtual;
  const emAndamento = metas.filter((m) => metaEmAndamento(m) && noFiltroAno(m) && jaIniciouNoMes(m));
  const semDataAlvo = emAndamento.filter((m) => !m.dataAlvo).length;
  const comprometimentoMes = emAndamento
    .filter((m) => m.dataAlvo)
    .map((m) => ({
      id: m.id, nome: m.nome.length > 18 ? `${m.nome.slice(0, 17)}…` : m.nome,
      sugerido: Math.round(valorSugeridoMeta(m) * 100) / 100,
      aportado: (m.movimentos || []).filter((mv) => mv.tipo === "aporte" && !ehTransferencia(mv) && (mv.data || "").startsWith(prefixoMesAtual)).reduce((s, mv) => s + (Number(mv.valor) || 0), 0)
    }))
    .filter((r) => r.sugerido > 0 || r.aportado > 0);
  const totalSugeridoMes = comprometimentoMes.reduce((s, r) => s + r.sugerido, 0);
  const totalAportadoMes = comprometimentoMes.reduce((s, r) => s + r.aportado, 0);
  const receitaMesAtual = receitaDoMes(db.transacoes, anoAtualNum, mesAtualIdx);
  const pctReceitaMes = receitaMesAtual > 0 ? (totalSugeridoMes / receitaMesAtual) * 100 : null;

  /* ---------- Comprometimento do ANO: só as metas que se concluem no ano escolhido ---------- */
  const metasConcluemNoAno = metas.filter((m) => metaEmAndamento(m) && m.dataAlvo && anoDaMeta(m) === anoGraficos);
  const dadosAno = MESES.map((rotulo, i) => {
    const ym = `${anoGraficos}-${String(i + 1).padStart(2, "0")}`;
    const linha = { mes: rotulo };
    metasConcluemNoAno.forEach((m) => {
      const iv = intervaloAportesMeta(m);
      linha[m.id] = iv && iv.meses > 0 && ym >= iv.inicio && ym <= iv.fim ? Math.round(valorSugeridoMeta(m) * 100) / 100 : 0;
    });
    return linha;
  });
  const totalPorMesAno = dadosAno.map((l) => metasConcluemNoAno.reduce((s, m) => s + (l[m.id] || 0), 0));
  const totalFaltaAno = metasConcluemNoAno.reduce((s, m) => s + Math.max(0, (Number(m.valorAlvo) || 0) - saldoMeta(m)), 0);
  const picoMesAno = Math.max(0, ...totalPorMesAno);
  const mesesComAporte = totalPorMesAno.filter((v) => v > 0).length;

  const card = { background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow };
  const selFiltro = { ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12.5, flex: "none", width: "auto" };

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16, gap: 10, flexWrap: "wrap" }}>
        <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
          <span style={{ fontSize: 12, color: t.textMuted, fontWeight: 600 }}>Filtros</span>
          <select aria-label="Ano" value={anoFiltro} onChange={(e) => { const v = e.target.value; setAnoFiltro(v === "todos" ? "todos" : Number(v)); setMetaFiltroId(""); }} style={selFiltro}>
            <option value="todos">Todos os anos</option>
            {anosDisponiveis.map((a) => <option key={a} value={a}>Metas de {a}</option>)}
          </select>
          <select aria-label="Situação" value={situacaoFiltro} onChange={(e) => setSituacaoFiltro(e.target.value)} style={selFiltro}>
            <option value="andamento">Em andamento</option>
            <option value="concluidas">Concluídas</option>
            <option value="inativas">Inativas</option>
            <option value="todas">Todas as situações</option>
          </select>
          <select aria-label="Meta" value={metaFiltroId} onChange={(e) => setMetaFiltroId(e.target.value)} style={{ ...selFiltro, maxWidth: 200 }}>
            <option value="">Todas as metas</option>
            {opcoesMeta.map((m) => <option key={m.id} value={m.id}>{m.nome}</option>)}
          </select>
          {(situacaoFiltro !== "andamento" || metaFiltroId) && (
            <button onClick={() => { setSituacaoFiltro("andamento"); setMetaFiltroId(""); }} style={{ background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600 }}>limpar</button>
          )}
        </div>
        <button onClick={() => setModal({})} style={btnPrimary(t)}><Plus size={15} /> Nova Meta</button>
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.3fr 1.1fr", gap: 14, marginBottom: 14 }}>
        <div style={card}>
          <SectionTitle t={t} title="Grau de Compromisso" icon={Target} />
          <div style={{ display: "flex", gap: 16, flexWrap: "wrap", justifyContent: "space-around" }}>
            {[
              { titulo: anoFiltro === "todos" ? "Metas que fecham (todos os anos)" : `Metas que fecham em ${anoFiltro}`, grau: grauCompromisso, falta: valorAAtingir, aportado: totalSaldo, qtd: metasAtivas.length, nota: anoFiltro === "todos" ? "Todas as metas ativas." : `Só as metas que terminam em ${anoFiltro}.` },
              { titulo: "Metas em andamento", grau: grauAndamento, falta: andFalta, aportado: andSaldo, qtd: metasAndGrau.length, nota: anoFiltro === "todos" ? "Todas as metas ainda não concluídas." : `Metas em andamento em ${anoFiltro}: já iniciadas até esse ano e que terminam nele ou depois.` }
            ].map((g) => (
              <div key={g.titulo} style={{ flex: "1 1 180px", minWidth: 170 }}>
                <div style={{ fontSize: 12.5, fontWeight: 700, textAlign: "center", marginBottom: 2 }}>{g.titulo}</div>
                <div style={{ fontSize: 11, color: t.textMuted, textAlign: "center" }}>{g.qtd} meta(s)</div>
                <div style={{ position: "relative", height: 130 }}>
                  <ResponsiveContainer width="100%" height="100%">
                    <RadialBarChart innerRadius="72%" outerRadius="100%" barSize={12} data={[{ value: Math.min(g.grau, 100), fill: t.primary }]} startAngle={90} endAngle={-270}>
                      <PolarAngleAxis type="number" domain={[0, 100]} angleAxisId={0} tick={false} />
                      <RadialBar dataKey="value" background={{ fill: t.surfaceAlt }} cornerRadius={8} isAnimationActive={false} />
                    </RadialBarChart>
                  </ResponsiveContainer>
                  <div style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", justifyContent: "center" }}>
                    <span className="mono" style={{ fontSize: 22, fontWeight: 700, color: t.primary }}>{g.grau}%</span>
                  </div>
                </div>
                <div style={{ fontSize: 12, marginTop: 6 }}>Valor a atingir: <strong className="mono" style={{ color: t.danger }}>{fmtBRL(g.falta)}</strong></div>
                <div style={{ fontSize: 12 }}>Valor já aportado: <strong className="mono" style={{ color: t.primary }}>{fmtBRL(g.aportado)}</strong></div>
                <div style={{ fontSize: 11, color: t.textMuted, marginTop: 4 }}>{g.nota}</div>
              </div>
            ))}
          </div>
        </div>

        <div style={card}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12, flexWrap: "wrap", gap: 8 }}>
            <SectionTitle t={t} title="Resumo de Aportes por Período" icon={HistoryIcon} />
            <div style={{ display: "flex", gap: 6, background: t.surfaceAlt, padding: 3, borderRadius: 9 }}>
              {[["mes", "Mês"], ["personalizado", "Período"]].map(([id, label]) => (
                <button key={id} onClick={() => setModoPeriodo(id)} style={{ padding: "5px 12px", borderRadius: 7, border: "none", fontSize: 11.5, fontWeight: 600, background: modoPeriodo === id ? t.surface : "transparent", color: modoPeriodo === id ? t.text : t.textMuted, boxShadow: modoPeriodo === id ? t.shadow : "none" }}>
                  {label}
                </button>
              ))}
            </div>
          </div>

          {modoPeriodo === "mes" ? (
            <div style={{ display: "flex", gap: 6, marginBottom: 12 }}>
              <select value={mesResumo} onChange={(e) => setMesResumo(Number(e.target.value))} style={{ ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12.5, minWidth: 116, flex: "none" }}>
                {MESES_LONGOS.map((m, i) => <option key={m} value={i}>{m}</option>)}
              </select>
              <select value={anoResumo} onChange={(e) => setAnoResumo(Number(e.target.value))} style={{ ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12.5, minWidth: 64, flex: "none" }}>
                {Array.from({ length: 6 }, (_, i) => hoje.getFullYear() - 3 + i).map((a) => <option key={a} value={a}>{a}</option>)}
              </select>
            </div>
          ) : (
            <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 12, flexWrap: "wrap" }}>
              <InputData value={dataIniResumo} onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIniResumo || "").slice(0, 7)) setDataFimResumo(fimDoMesISO(v)); setDataIniResumo(v); }} onBlurAjuste={() => { if (dataIniResumo && dataFimResumo && dataIniResumo > dataFimResumo) setDataFimResumo(fimDoMesISO(dataIniResumo)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto" }} />
              <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
              <InputData value={dataFimResumo} onCommit={setDataFimResumo} onBlurAjuste={() => { if (dataIniResumo && dataFimResumo && dataFimResumo < dataIniResumo) setDataIniResumo(inicioDoMesISO(dataFimResumo)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto" }} />
            </div>
          )}

          {resumoPeriodo.length === 0 ? (
            <EmptyState t={t} text="Nenhum aporte ou retirada registrado nesse período." />
          ) : (
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                <thead>
                  <tr style={{ background: t.primary, color: "#fff" }}>
                    <th style={{ padding: "8px 10px", textAlign: "left", borderRadius: "8px 0 0 8px", fontWeight: 600 }}>Meta</th>
                    <th style={{ padding: "8px 10px", textAlign: "right", fontWeight: 600 }}>Aportado</th>
                    <th style={{ padding: "8px 10px", textAlign: "right", fontWeight: 600, borderRadius: "0 8px 8px 0" }}>Retirado</th>
                  </tr>
                </thead>
                <tbody>
                  {resumoPeriodo.map((r) => (
                    <tr key={r.id}>
                      <td style={{ ...tdStyle(t), padding: "8px 10px" }}>{r.nome}</td>
                      <td className="mono" style={{ ...tdStyle(t), padding: "8px 10px", textAlign: "right", color: t.primary }}>{fmtBRL(r.aportado)}</td>
                      <td className="mono" style={{ ...tdStyle(t), padding: "8px 10px", textAlign: "right", color: r.retirado > 0 ? t.danger : t.textMuted }}>{r.retirado > 0 ? fmtBRL(r.retirado) : "—"}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr>
                    <td style={{ padding: "9px 10px", fontWeight: 700, fontSize: 12.5 }}>Total</td>
                    <td className="mono" style={{ padding: "9px 10px", textAlign: "right", fontWeight: 700, color: t.primary }}>{fmtBRL(totalAportadoPeriodo)}</td>
                    <td className="mono" style={{ padding: "9px 10px", textAlign: "right", fontWeight: 700, color: t.danger }}>{totalRetiradoPeriodo > 0 ? fmtBRL(totalRetiradoPeriodo) : "—"}</td>
                  </tr>
                </tfoot>
              </table>
            </div>
          )}
          <div style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>Transferências entre metas não entram aqui (não são dinheiro novo); elas aparecem no histórico de cada meta.</div>
        </div>
      </div>

      {/* Comprometimento do mês e do ano */}
      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1.4fr", gap: 14, marginBottom: 20 }}>
        <div style={card}>
          <SectionTitle t={t} title={`Comprometimento do mês · ${MESES_LONGOS[mesAtualIdx]}`} icon={Wallet} />
          <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 8 }}>Metas em andamento que já começaram a aportar (conforme o filtro de ano): aporte sugerido x o que já foi aportado neste mês.</div>
          {comprometimentoMes.length === 0 ? (
            <EmptyState t={t} text="Nenhuma meta em andamento com data alvo." />
          ) : (
            <>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(110px, 1fr))", gap: 10, marginBottom: 10 }}>
                <MiniStat t={t} label="Sugerido no mês" valor={fmtBRL(totalSugeridoMes)} destaque />
                <MiniStat t={t} label="Já aportado" valor={fmtBRL(totalAportadoMes)} />
                <MiniStat t={t} label="% da receita do mês" valor={pctReceitaMes === null ? "—" : `${pctReceitaMes.toFixed(1).replace(".", ",")}%`} />
              </div>
              <div style={{ height: 36 + comprometimentoMes.length * 40 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={comprometimentoMes} layout="vertical" margin={{ left: 0, right: 16, top: 0, bottom: 0 }}>
                    <CartesianGrid stroke={t.border} horizontal={false} />
                    <XAxis type="number" tickFormatter={tickCompacto} tick={{ fontSize: 10.5, fill: t.textMuted }} axisLine={false} tickLine={false} />
                    <YAxis type="category" dataKey="nome" width={118} tick={{ fontSize: 11, fill: t.text }} axisLine={false} tickLine={false} />
                    <Tooltip formatter={(v) => fmtBRL(v)} contentStyle={tooltipBox(t)} cursor={{ fill: t.surfaceAlt }} />
                    <Legend wrapperStyle={{ fontSize: 11 }} />
                    <Bar dataKey="sugerido" name="Sugerido" fill={t.accent} radius={[0, 4, 4, 0]} barSize={11} isAnimationActive={false} />
                    <Bar dataKey="aportado" name="Aportado" fill={t.primary} radius={[0, 4, 4, 0]} barSize={11} isAnimationActive={false} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
              {semDataAlvo > 0 && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 6 }}>{semDataAlvo} meta(s) sem data alvo não entram no cálculo.</div>}
            </>
          )}
        </div>

        <div style={card}>
          <SectionTitle t={t} title={`Comprometimento do ano · metas que terminam em ${anoGraficos}`} icon={BarChart3} />
          <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 8 }}>Quanto aportar por mês até concluir cada meta do ano. Metas que terminam em outro ano não entram.</div>
          {metasConcluemNoAno.length === 0 ? (
            <EmptyState t={t} text={`Nenhuma meta em andamento termina em ${anoGraficos}.`} />
          ) : (
            <>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(110px, 1fr))", gap: 10, marginBottom: 10 }}>
                <MiniStat t={t} label="Falta aportar" valor={fmtBRL(totalFaltaAno)} destaque />
                <MiniStat t={t} label="Maior mês" valor={fmtBRL(picoMesAno)} />
                <MiniStat t={t} label="Meses com aporte" valor={String(mesesComAporte)} />
              </div>
              <div style={{ height: 210 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={dadosAno} margin={{ left: 0, right: 8, top: 4, bottom: 0 }}>
                    <CartesianGrid stroke={t.border} vertical={false} />
                    <XAxis dataKey="mes" tick={{ fontSize: 10.5, fill: t.textMuted }} axisLine={false} tickLine={false} />
                    <YAxis tickFormatter={tickCompacto} width={38} tick={{ fontSize: 10.5, fill: t.textMuted }} axisLine={false} tickLine={false} />
                    <Tooltip formatter={(v) => fmtBRL(v)} contentStyle={tooltipBox(t)} cursor={{ fill: t.surfaceAlt }} />
                    <Legend wrapperStyle={{ fontSize: 11 }} />
                    {metasConcluemNoAno.map((m, i) => (
                      <Bar key={m.id} dataKey={m.id} name={m.nome} stackId="a" fill={PALETA_METAS[i % PALETA_METAS.length]} isAnimationActive={false} />
                    ))}
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </>
          )}
        </div>
      </div>

      {metasListadas.length === 0 ? (
        <EmptyState t={t} text={metas.length === 0 ? "Nenhuma meta cadastrada ainda. Clique em “Nova Meta” para começar." : "Nenhuma meta encontrada para esses filtros."} />
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(260px, 1fr))", gap: 16 }}>
          {metasListadas.map((meta) => {
            const est = estimativaSaldoMeta(meta);
            const saldo = est.saldo;
            const pct = meta.valorAlvo ? Math.min(100, Math.round((saldo / meta.valorAlvo) * 100)) : 0;
            const sugerido = valorSugeridoMeta(meta);
            const intervaloMeta = intervaloAportesMeta(meta);
            return (
              <div key={meta.id} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, overflow: "hidden", boxShadow: t.shadow, opacity: meta.status === "inativo" ? 0.55 : 1 }}>
                <div style={{ aspectRatio: "3 / 1", background: meta.imagem ? `url("${meta.imagem}") center/cover no-repeat` : t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center" }}>
                  {!meta.imagem && <Target size={28} color={t.textMuted} />}
                </div>
                <div style={{ padding: 16 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 10, gap: 8 }}>
                    <div style={{ fontWeight: 600, fontSize: 14 }}>{meta.nome}</div>
                    <div style={{ display: "flex", gap: 4 }}>
                      <IconBtn t={t} title="Duplicar meta" onClick={() => duplicarMeta(meta)}><Copy size={14} /></IconBtn>
                      <IconBtn t={t} title="Configurações" onClick={() => setMetaAbertaId(meta.id)}><Settings size={14} /></IconBtn>
                    </div>
                  </div>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 6 }}>
                    <span className="mono" style={{ color: t.textMuted }}>{fmtBRL(saldo)}</span>
                    <span className="mono" style={{ color: t.textMuted }}>{fmtBRL(meta.valorAlvo)}</span>
                  </div>
                  <div style={{ height: 8, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden" }}>
                    <div style={{ height: "100%", width: `${pct}%`, background: t.primary, borderRadius: 6 }} />
                  </div>
                  <div style={{ display: "flex", justifyContent: "space-between", marginTop: 6 }}>
                    <span style={{ fontSize: 11, color: t.textMuted }}>{pct}% concluído{est.dataRegistro ? " · saldo da caixinha" : ""}</span>
                    {meta.dataAlvo && <span style={{ fontSize: 11, color: t.textMuted }}>até {dataBR(meta.dataAlvo)}</span>}
                  </div>
                  <div style={{ marginTop: 10, background: `${t.accent}15`, borderRadius: 8, padding: "7px 10px", fontSize: 11 }}>
                    Aporte sugerido: <strong className="mono">{fmtBRL(sugerido)}</strong>/mês{intervaloMeta && intervaloMeta.meses > 0 ? <span style={{ color: t.textMuted }}> · {intervaloMeta.meses} {intervaloMeta.meses === 1 ? "aporte" : "aportes"}</span> : null}
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {modal && <ModalMeta t={t} db={db} dado={modal.dado} duplicando={modal.duplicando} onClose={() => setModal(null)} onSave={salvarMeta} />}
    </div>
  );
});

function MiniStat({ t, label, valor, destaque }) {
  return (
    <div>
      <div style={{ fontSize: 11, color: t.textMuted, marginBottom: 3 }}>{label}</div>
      <div className="mono" style={{ fontSize: 15, fontWeight: 700, color: destaque ? t.accent : t.text }}>{valor}</div>
    </div>
  );
}

function MetaDetalhe({ t, meta, permiteDeletar, onVoltar, onRegistrarMovimento, onExcluirMovimento, onRegistrarSaldo, onExcluirRegistroSaldo, onEditar, onDuplicar, onTransferir, onAlternarStatus }) {
  const [tipoMov, setTipoMov] = useState("aporte");
  const [centavos, setCentavos] = useState(0);
  const [dataMov, setDataMov] = useState(hojeISO());
  const [excluindoMovimento, setExcluindoMovimento] = useState(null);
  const [centavosSaldo, setCentavosSaldo] = useState(0);
  const [dataSaldo, setDataSaldo] = useState(hojeISO());
  const [excluindoRegistro, setExcluindoRegistro] = useState(null);

  const est = estimativaSaldoMeta(meta);
  const saldo = est.saldo;
  const rend = rendimentoMeta(meta);
  const variacao = variacaoMeta(meta);
  const pct = meta.valorAlvo ? Math.min(100, Math.round((saldo / meta.valorAlvo) * 100)) : 0;
  const sugerido = valorSugeridoMeta(meta);
  const intervalo = intervaloAportesMeta(meta);
  const meses = intervalo ? intervalo.meses : null;
  const fmtPctMeta = (v) => `${v >= 0 ? "+" : "−"}${Math.abs(v).toFixed(2).replace(".", ",")}%`;

  const registrar = () => {
    const valor = centavos / 100;
    if (valor <= 0) return;
    onRegistrarMovimento({ tipo: tipoMov, valor, data: dataMov });
    setCentavos(0);
  };

  // diferença entre o saldo informado do banco e o que o sistema calcula na mesma data
  const saldoSistemaNaData = dataISOValida(dataSaldo) ? estimativaSaldoMeta({ ...meta, registros: (meta.registros || []).filter((r) => r.data !== dataSaldo) }, dataSaldo).saldo : saldo;
  const diferenca = centavosSaldo / 100 - saldoSistemaNaData;
  const registrarSaldo = () => {
    if (!dataISOValida(dataSaldo)) return;
    onRegistrarSaldo({ data: dataSaldo, saldo: centavosSaldo / 100 });
    setCentavosSaldo(0);
  };

  const historico = [...(meta.movimentos || [])].sort((a, b) => (b.data || "").localeCompare(a.data || "") || (b.criadoEm || "").localeCompare(a.criadoEm || ""));
  const registrosSaldo = [...(meta.registros || [])].sort((a, b) => (b.data || "").localeCompare(a.data || ""));
  const card = { background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow };

  return (
    <div style={{ maxWidth: 900, margin: "0 auto" }}>
      <button onClick={onVoltar} style={{ display: "flex", alignItems: "center", gap: 6, background: "none", border: "none", color: t.primary, fontSize: 13, fontWeight: 600, marginBottom: 14 }}>
        <ChevronLeft size={16} /> Voltar para metas
      </button>

      <div style={{ ...card, padding: 0, overflow: "hidden", marginBottom: 16 }}>
        <div style={{ aspectRatio: "3 / 1", background: meta.imagem ? `url("${meta.imagem}") center/cover no-repeat` : t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center", position: "relative" }}>
          {!meta.imagem && <Target size={36} color={t.textMuted} />}
          <div style={{ position: "absolute", top: 12, right: 12, display: "flex", gap: 8 }}>
            <IconBtn t={t} title="Duplicar meta" onClick={onDuplicar}><Copy size={14} /></IconBtn>
            <IconBtn t={t} title="Editar" onClick={onEditar}><Pencil size={14} /></IconBtn>
            <IconBtn t={t} title={meta.status === "ativo" ? "Inativar" : "Ativar"} onClick={onAlternarStatus}><Power size={14} /></IconBtn>
          </div>
        </div>
        <div style={{ padding: 20 }}>
          <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 14 }}>
            {meta.nome} {meta.status === "inativo" && <span style={{ fontSize: 11, color: t.textMuted, fontWeight: 500 }}>(inativa)</span>}
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: 14, marginBottom: 16 }}>
            <MiniStat t={t} label={est.estimado ? "Saldo atual (estimado)" : "Saldo atual"} valor={fmtBRL(saldo)} />
            <MiniStat t={t} label="Valor alvo" valor={fmtBRL(meta.valorAlvo)} />
            <MiniStat t={t} label="Data alvo" valor={meta.dataAlvo ? dataBR(meta.dataAlvo) : "não definida"} />
            <MiniStat t={t} label="Aportes a partir de" valor={intervalo ? rotuloMesISO(intervalo.inicio) : "—"} />
            <MiniStat t={t} label="Aporte sugerido/mês" valor={fmtBRL(sugerido)} destaque />
            {rend && <MiniStat t={t} label="Rendimento acumulado" valor={`${rend.valor >= 0 ? "+" : "−"} ${fmtBRL(Math.abs(rend.valor))}${rend.pct !== null ? ` (${fmtPctMeta(rend.pct)})` : ""}`} />}
            {variacao && variacao.pct !== null && <MiniStat t={t} label="Variação (último saldo)" valor={fmtPctMeta(variacao.pct)} />}
          </div>
          <div style={{ height: 10, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden", marginBottom: 6 }}>
            <div style={{ height: "100%", width: `${pct}%`, background: t.primary, borderRadius: 6 }} />
          </div>
          <div style={{ fontSize: 12, color: t.textMuted }}>
            {pct}% concluído{meses !== null && meses > 0 ? ` · ${meses} ${meses === 1 ? "aporte previsto" : "aportes previstos"} (${rotuloMesISO(intervalo.inicio)} a ${rotuloMesISO(intervalo.fim)})` : ""}
          </div>
        </div>
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1.3fr", gap: 16 }}>
        <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          <div style={card}>
            <SectionTitle t={t} title="Registrar movimento" icon={Wallet} />
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 12 }}>
              {["aporte", "retirada"].map((op) => (
                <button key={op} onClick={() => setTipoMov(op)} style={{ padding: "9px 0", borderRadius: 9, border: `1px solid ${tipoMov === op ? t.primary : t.border}`, background: tipoMov === op ? `${t.primary}18` : "transparent", color: tipoMov === op ? t.primary : t.text, fontWeight: 600, fontSize: 13, textTransform: "capitalize" }}>
                  {op}
                </button>
              ))}
            </div>
            <Field label="Valor" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
              <CurrencyInput t={t} centavos={centavos} onChange={setCentavos} />
            </Field>
            <Field label="Data" t={t} icon={<Calendar size={14} />}>
              <InputData value={dataMov} onCommit={setDataMov} style={inputStyle(t)} />
            </Field>
            <div style={{ fontSize: 11, color: t.textMuted, margin: "6px 0 14px" }}>Sugerido: {fmtBRL(sugerido)} — mas você pode registrar qualquer valor.</div>
            <button disabled={centavos <= 0} onClick={registrar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: centavos > 0 ? 1 : 0.6 }}>
              <Check size={15} /> Registrar
            </button>
            <button onClick={onTransferir} style={{ ...btnGhost(t), width: "100%", justifyContent: "center", marginTop: 8 }}>
              <ArrowLeftRight size={15} /> Transferir saldo para outra meta
            </button>
          </div>

          <div style={card}>
            <SectionTitle t={t} title="Atualizar saldo da caixinha" icon={PiggyBank} />
            <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 10 }}>Informe o saldo que aparece no banco (com o rendimento). O sistema calcula quanto rendeu e passa a usar esse saldo.</div>
            <Field label="Saldo no banco" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
              <CurrencyInput t={t} centavos={centavosSaldo} onChange={setCentavosSaldo} />
            </Field>
            <Field label="Data do saldo" t={t} icon={<Calendar size={14} />}>
              <InputData value={dataSaldo} onCommit={setDataSaldo} style={inputStyle(t)} />
            </Field>
            {centavosSaldo > 0 && (
              <div style={{ fontSize: 12, margin: "6px 0 10px", background: t.surfaceAlt, borderRadius: 8, padding: "8px 10px" }}>
                Saldo no sistema: <strong className="mono">{fmtBRL(saldoSistemaNaData)}</strong><br />
                Diferença (rendimento): <strong className="mono" style={{ color: diferenca >= 0 ? t.primary : t.danger }}>{diferenca >= 0 ? "+" : "−"} {fmtBRL(Math.abs(diferenca))}</strong>
              </div>
            )}
            <button disabled={centavosSaldo <= 0 || !dataISOValida(dataSaldo)} onClick={registrarSaldo} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: centavosSaldo > 0 ? 1 : 0.6 }}>
              <Check size={15} /> Registrar saldo
            </button>
          </div>
        </div>

        <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          <div style={card}>
            <SectionTitle t={t} title="Extrato da meta" icon={HistoryIcon} />
            {historico.length === 0 ? (
              <EmptyState t={t} text="Nenhum aporte ou retirada registrado ainda." />
            ) : (
              <div style={{ display: "flex", flexDirection: "column", maxHeight: 340, overflowY: "auto" }}>
                {historico.map((mov) => {
                  const tr = mov.transferencia;
                  const rotulo = tr ? (mov.tipo === "retirada" ? `Transferência para ${tr.paraNome}` : `Transferência de ${tr.deNome}`) : mov.tipo;
                  return (
                    <div key={mov.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "9px 0", borderBottom: `1px solid ${t.border}`, gap: 10 }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 8, minWidth: 0, flex: 1 }}>
                        {tr ? <ArrowLeftRight size={14} color={mov.tipo === "aporte" ? t.primary : t.danger} /> : mov.tipo === "aporte" ? <ArrowUpCircle size={14} color={t.primary} /> : <ArrowDownCircle size={14} color={t.danger} />}
                        <div style={{ minWidth: 0 }}>
                          <div style={{ fontSize: 12.5, textTransform: tr ? "none" : "capitalize" }}>{rotulo}</div>
                          {mov.obs ? <div style={{ fontSize: 10.5, color: t.textMuted }}>{mov.obs}</div> : null}
                        </div>
                      </div>
                      <span className="mono" style={{ fontSize: 10.5, color: t.textMuted }}>{dataBR(mov.data)}</span>
                      <span className="mono" style={{ fontSize: 13, fontWeight: 600, color: mov.tipo === "aporte" ? t.primary : t.danger }}>
                        {mov.tipo === "aporte" ? "+" : "−"} {fmtBRL(mov.valor)}
                      </span>
                      {permiteDeletar && (
                        <button title="Excluir de vez" onClick={() => setExcluindoMovimento(mov)} style={{ background: "none", border: "none", color: t.danger, display: "flex", padding: 6 }}>
                          <Trash2 size={12} />
                        </button>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          <div style={card}>
            <SectionTitle t={t} title="Saldos registrados da caixinha" icon={PiggyBank} />
            {registrosSaldo.length === 0 ? (
              <EmptyState t={t} text="Nenhum saldo da caixinha registrado ainda." />
            ) : (
              <div style={{ display: "flex", flexDirection: "column", maxHeight: 220, overflowY: "auto" }}>
                {registrosSaldo.map((r) => (
                  <div key={r.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "8px 0", borderBottom: `1px solid ${t.border}`, gap: 10 }}>
                    <span className="mono" style={{ fontSize: 11.5, color: t.textMuted }}>{dataBR(r.data)}</span>
                    <span className="mono" style={{ fontSize: 13, fontWeight: 600 }}>{fmtBRL(r.saldo)}</span>
                    {permiteDeletar && (
                      <button title="Excluir saldo" onClick={() => setExcluindoRegistro(r)} style={{ background: "none", border: "none", color: t.danger, display: "flex", padding: 6 }}>
                        <Trash2 size={12} />
                      </button>
                    )}
                  </div>
                ))}
              </div>
            )}
            <div style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>Para corrigir um saldo, registre outro na mesma data.</div>
          </div>
        </div>
      </div>
      {excluindoMovimento && (
        <ModalConfirmarExclusao t={t} titulo={excluindoMovimento.transferencia ? "Excluir Transferência" : excluindoMovimento.tipo === "aporte" ? "Excluir Aporte" : "Excluir Retirada"}
          mensagem={excluindoMovimento.transferencia
            ? `Excluir a transferência de ${fmtBRL(excluindoMovimento.valor)} entre ${excluindoMovimento.transferencia.deNome} e ${excluindoMovimento.transferencia.paraNome}? Ela some das duas metas.`
            : `Excluir esse(a) ${excluindoMovimento.tipo} de ${fmtBRL(excluindoMovimento.valor)} de vez?`}
          onClose={() => setExcluindoMovimento(null)}
          onConfirmar={() => { onExcluirMovimento(excluindoMovimento); setExcluindoMovimento(null); }}
        />
      )}
      {excluindoRegistro && (
        <ModalConfirmarExclusao t={t} titulo="Excluir Saldo Registrado"
          mensagem={`Excluir o saldo de ${fmtBRL(excluindoRegistro.saldo)} registrado em ${dataBR(excluindoRegistro.data)}?`}
          onClose={() => setExcluindoRegistro(null)}
          onConfirmar={() => { onExcluirRegistroSaldo(excluindoRegistro); setExcluindoRegistro(null); }}
        />
      )}
    </div>
  );
}

function ModalTransferirMeta({ t, origem, metas, onClose, onConfirmar }) {
  const destinos = metas.filter((m) => m.id !== origem.id && m.status !== "inativo");
  const saldoOrigem = saldoMeta(origem);
  const [destinoId, setDestinoId] = useState(destinos[0]?.id || "");
  const [centavos, setCentavos] = useState(0);
  const [data, setData] = useState(hojeISO());
  const [obs, setObs] = useState("");
  const valor = centavos / 100;
  const excede = valor > saldoOrigem + 0.001;
  const valido = !!destinoId && valor > 0 && !excede && dataISOValida(data);
  const destino = destinos.find((m) => m.id === destinoId);

  return (
    <ModalShell t={t} title="Transferir saldo entre metas" onClose={onClose}>
      <div style={{ fontSize: 12.5, marginBottom: 12 }}>
        Sai de <strong>{origem.nome}</strong> · saldo disponível <strong className="mono">{fmtBRL(saldoOrigem)}</strong>
      </div>
      {destinos.length === 0 ? (
        <p style={{ fontSize: 12.5, color: t.danger }}>Não há outra meta ativa para receber a transferência. Crie ou ative uma meta primeiro.</p>
      ) : (
        <>
          <Field label="Meta de destino" t={t} icon={<Target size={14} />}>
            <select value={destinoId} onChange={(e) => setDestinoId(e.target.value)} style={selectStyle(t)}>
              {destinos.map((m) => <option key={m.id} value={m.id}>{m.nome}</option>)}
            </select>
          </Field>
          <Field label="Valor a transferir" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
            <CurrencyInput t={t} centavos={centavos} onChange={setCentavos} />
          </Field>
          <button type="button" onClick={() => setCentavos(Math.round(Math.max(0, saldoOrigem) * 100))} style={{ background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600, margin: "-4px 0 8px", padding: 0 }}>
            transferir tudo ({fmtBRL(Math.max(0, saldoOrigem))})
          </button>
          {excede && <p style={{ fontSize: 11.5, color: t.danger, margin: "0 0 8px" }}>O valor é maior que o saldo da meta de origem.</p>}
          <Field label="Data" t={t} icon={<Calendar size={14} />}>
            <InputData value={data} onCommit={setData} style={inputStyle(t)} />
          </Field>
          <Field label="Observação (opcional)" t={t} icon={<StickyNote size={14} />}>
            <input value={obs} onChange={(e) => setObs(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: SOBRA DO DESCONTO À VISTA" />
          </Field>
          <p style={{ fontSize: 11, color: t.textMuted, margin: "2px 0 14px" }}>O histórico fica nas duas metas: em {origem.nome} aparece como saída para {destino?.nome || "…"} e lá como entrada vinda daqui.</p>
          <button disabled={!valido} onClick={() => onConfirmar(destinoId, valor, data, obs.trim())} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}>
            <ArrowLeftRight size={15} /> Transferir
          </button>
        </>
      )}
    </ModalShell>
  );
}

/* Campo de mês (AAAA-MM). Como o de data, só envia ao formulário um mês completo e plausível. */
const mesISOValido = (v) => /^\d{4}-(0[1-9]|1[0-2])$/.test(v || "") && Number(v.slice(0, 4)) >= 1900 && Number(v.slice(0, 4)) <= 2100;
function InputMes({ value, onCommit, style, ...rest }) {
  const [rascunho, setRascunho] = useState(value || "");
  useEffect(() => { setRascunho(value || ""); }, [value]);
  return (
    <input
      type="month" value={rascunho} style={style} {...rest}
      onChange={(e) => { const v = e.target.value; setRascunho(v); if (mesISOValido(v)) onCommit(v); }}
      onBlur={() => { if (rascunho !== "" && !mesISOValido(rascunho)) setRascunho(value || ""); }}
    />
  );
}

function ModalMeta({ t, db, dado, duplicando, onClose, onSave }) {
  const [nome, setNome] = useState(dado?.nome || "");
  const [centavosAlvo, setCentavosAlvo] = useState(Math.round((Number(dado?.valorAlvo) || 0) * 100));
  const [dataAlvo, setDataAlvo] = useState(dado?.dataAlvo || "");
  const [primeiroAporte, setPrimeiroAporte] = useState(dado?.primeiroAporte || "");
  const [imagem, setImagem] = useState(dado?.imagem || null);
  const [erroImg, setErroImg] = useState("");
  const editando = !!dado?.id;
  // Lançar os aportes propostos como despesas mensais (só ao criar/duplicar)
  const contasAtivas = ordenarPorNome((db?.contas || []).filter((c) => c.status === "ativo"), "nomeConta");
  const catsDespesa = ordenarPorNome((db?.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo" && !ehCategoriaSistema(c)));
  const [lancar, setLancar] = useState(false);
  const [contaId, setContaId] = useState("");
  const [diaVenc, setDiaVenc] = useState("5");
  const [catId, setCatId] = useState(() => (catsDespesa.find((c) => semAcento(c.nome).includes("INVESTIMENTO")) || {}).id || "");
  const [subId, setSubId] = useState("");
  const subsDaCat = ordenarPorNome((db?.subcategorias || []).filter((s) => s.categoriaId === catId && s.status === "ativo"));

  const escolherImagem = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErroImg("");
    if (!file.type.startsWith("image/")) { setErroImg("Selecione um arquivo de imagem."); return; }
    try {
      const dataUrl = await fileToCoverDataURL(file, 900, 300); // já recorta no formato 3:1 que a tela usa
      setImagem(dataUrl);
    } catch (err) {
      setErroImg("Não foi possível carregar essa imagem.");
    }
  };

  // o 1º aporte não pode ser depois do mês da data alvo
  const aporteDepoisDoAlvo = !!(dataAlvo && primeiroAporte && primeiroAporte > dataAlvo.slice(0, 7));
  const diaNum = Number(diaVenc);
  // Ao criar/duplicar, ou ao editar uma meta que ainda não tem despesas lançadas (gera só o que falta: valor alvo − o que já foi aportado)
  const jaTemDespesas = editando && (db?.transacoes || []).some((x) => x.metaId === dado.id && x.status !== "cancelado");
  const podeLancar = !jaTemDespesas && !aporteDepoisDoAlvo && centavosAlvo > 0 && (!editando || centavosAlvo / 100 > saldoMeta(dado));
  const lancarAtivo = lancar && podeLancar;
  const valido = nome.trim() && centavosAlvo > 0 && !aporteDepoisDoAlvo && (!lancarAtivo || (contaId && catId && diaNum >= 1 && diaNum <= 31));
  const metaPrev = { valorAlvo: centavosAlvo / 100, dataAlvo: dataAlvo || null, primeiroAporte: primeiroAporte || null, movimentos: dado?.movimentos || [], registros: dado?.registros || [] };
  const intervaloPrev = intervaloAportesMeta(metaPrev);

  const nAportes = intervaloPrev && intervaloPrev.meses > 0 ? intervaloPrev.meses : 0;
  const salvar = () => {
    onSave(
      { id: dado?.id, nome: nome.trim(), valorAlvo: centavosAlvo / 100, dataAlvo: dataAlvo || null, primeiroAporte: primeiroAporte || null, imagem },
      lancarAtivo && nAportes > 0 ? { contaId, dia: diaNum, categoriaId: catId, subcategoriaId: subId || null, inicio: intervaloPrev.inicio, meses: nAportes, totalCentavos: editando ? Math.max(0, Math.round((centavosAlvo / 100 - saldoMeta(dado)) * 100)) : centavosAlvo } : null
    );
  };

  return (
    <ModalShell t={t} title={editando ? "Editar Meta" : duplicando ? "Duplicar Meta" : "Nova Meta"} onClose={onClose}>
      {duplicando && <p style={{ fontSize: 11.5, color: t.textMuted, margin: "0 0 12px" }}>Cópia da meta com as datas avançadas 1 ano e sem histórico de aportes. Ajuste o que precisar e salve.</p>}
      <label style={{ display: "block", cursor: "pointer", marginBottom: 6 }}>
        <div style={{ aspectRatio: "3 / 1", borderRadius: 12, overflow: "hidden", background: t.surfaceAlt, border: `1.5px dashed ${t.border}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
          {imagem ? <img src={imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : (
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 6, color: t.textMuted }}>
              <ImagePlus size={20} />
              <span style={{ fontSize: 11 }}>Adicionar capa</span>
            </div>
          )}
        </div>
        <input type="file" accept="image/*" onChange={escolherImagem} style={{ display: "none" }} />
      </label>
      <div style={{ fontSize: 11, color: t.textMuted, marginBottom: 10 }}>Tamanho ideal: <strong>1200 × 400 px</strong> (proporção 3:1, paisagem). Outras imagens são recortadas no centro para esse formato.</div>
      {erroImg && <div style={{ color: t.danger, fontSize: 12, marginBottom: 10 }}>{erroImg}</div>}
      {imagem && <button type="button" onClick={() => setImagem(null)} style={{ background: "none", border: "none", color: t.textMuted, fontSize: 11.5, marginBottom: 10 }}>Remover imagem</button>}

      <Field label="Nome da meta" t={t} icon={<Target size={14} />}>
        <input value={nome} onChange={(e) => setNome(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: RESERVA DE EMERGÊNCIA" />
      </Field>
      <Field label="Valor alvo" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
        <CurrencyInput t={t} centavos={centavosAlvo} onChange={setCentavosAlvo} />
      </Field>
      <Field label="Data que quero atingir" t={t} icon={<Calendar size={14} />}>
        <InputData value={dataAlvo} onCommit={setDataAlvo} permitirVazio style={inputStyle(t)} />
      </Field>
      <Field label="Mês do primeiro aporte (opcional)" t={t} icon={<Calendar size={14} />}>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <InputMes value={primeiroAporte} onCommit={setPrimeiroAporte} style={{ ...inputStyle(t), flex: 1 }} />
          {primeiroAporte && <button type="button" onClick={() => setPrimeiroAporte("")} style={{ background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600, whiteSpace: "nowrap" }}>limpar</button>}
        </div>
      </Field>
      {aporteDepoisDoAlvo && <p style={{ fontSize: 11.5, color: t.danger, margin: "-4px 0 10px" }}>O primeiro aporte não pode ser depois da data alvo.</p>}
      {!aporteDepoisDoAlvo && intervaloPrev && intervaloPrev.meses > 0 && centavosAlvo > 0 ? (
        <div style={{ background: `${t.primary}12`, border: `1px solid ${t.primary}44`, borderRadius: 10, padding: "8px 11px", margin: "-2px 0 12px", fontSize: 12.5 }}>
          Serão <strong>{intervaloPrev.meses} {intervaloPrev.meses === 1 ? "aporte" : "aportes"}</strong> de <strong className="mono">{fmtBRL(valorSugeridoMeta(metaPrev))}</strong>
          <span style={{ color: t.textMuted }}> ({rotuloMesISO(intervaloPrev.inicio)} a {rotuloMesISO(intervaloPrev.fim)})</span>
        </div>
      ) : null}
      {podeLancar && nAportes > 0 && (
        <div style={{ border: `1px solid ${t.border}`, borderRadius: 10, padding: "10px 12px", margin: "0 0 14px" }}>
          <label style={{ display: "flex", alignItems: "flex-start", gap: 8, cursor: "pointer", fontSize: 12.5, lineHeight: 1.45 }}>
            <input type="checkbox" checked={lancar} onChange={(e) => setLancar(e.target.checked)} style={{ marginTop: 2 }} />
            <span>Lançar os valores propostos nas <strong>despesas</strong> ({nAportes} {nAportes === 1 ? "lançamento" : "lançamentos"} de {fmtBRL(valorSugeridoMeta(metaPrev))})</span>
          </label>
          {editando && <p style={{ fontSize: 11, color: t.textMuted, margin: "6px 0 0 24px", lineHeight: 1.5 }}>Esta meta ainda não tem despesas lançadas. Já aportado: {fmtBRL(saldoMeta(dado))}; serão lançados só os {fmtBRL(Math.max(0, centavosAlvo / 100 - saldoMeta(dado)))} que faltam.</p>}
          {lancar && (
            <div style={{ marginTop: 10 }}>
              <Field label="Conta" t={t} icon={<Landmark size={14} />}>
                <select value={contaId} onChange={(e) => setContaId(e.target.value)} style={selectStyle(t)}>
                  <option value="">Selecione…</option>
                  {contasAtivas.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
                </select>
              </Field>
              <Field label="Vencimento (dia do mês)" t={t} icon={<Calendar size={14} />}>
                <input type="number" min={1} max={31} value={diaVenc} onChange={(e) => setDiaVenc(e.target.value)} style={inputStyle(t)} />
              </Field>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                <Field label="Categoria" t={t} icon={<Tags size={14} />}>
                  <select value={catId} onChange={(e) => { setCatId(e.target.value); setSubId(""); }} style={selectStyle(t)}>
                    <option value="">Selecione…</option>
                    {catsDespesa.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
                  </select>
                </Field>
                <Field label="Subcategoria (opcional)" t={t} icon={<Tags size={14} />}>
                  <select value={subId} onChange={(e) => setSubId(e.target.value)} style={selectStyle(t)} disabled={!subsDaCat.length}>
                    <option value="">—</option>
                    {subsDaCat.map((s2) => <option key={s2.id} value={s2.id}>{s2.nome}</option>)}
                  </select>
                </Field>
              </div>
              <p style={{ fontSize: 11, color: t.textMuted, margin: "2px 0 0", lineHeight: 1.5 }}>
                Serão criadas {nAportes} despesas <strong>pendentes</strong>, uma por mês, de {rotuloMesISO(intervaloPrev.inicio)} a {rotuloMesISO(intervaloPrev.fim)}, vencendo no dia {diaNum >= 1 && diaNum <= 31 ? diaNum : "—"}.
              </p>
            </div>
          )}
        </div>
      )}
      <p style={{ fontSize: 11, color: t.textMuted, margin: "-4px 0 14px" }}>O aporte mensal sugerido divide o que falta pelos meses entre o primeiro aporte e a data alvo (contando os dois). Sem o primeiro aporte, a contagem começa no mês que vem. É só uma referência: você pode aportar qualquer valor.</p>

      <button disabled={!valido} onClick={salvar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
      {editando && <p style={{ fontSize: 11, color: t.textMuted, textAlign: "center", marginTop: 10 }}>Metas não podem ser excluídas — apenas editadas ou inativadas, preservando o histórico.</p>}
    </ModalShell>
  );
}

/* ============================================================
   RELATÓRIOS
   ============================================================ */
const TIPOS_RELATORIO = [
  { id: "receitas", label: "Receitas" },
  { id: "despesas", label: "Despesas" },
  { id: "ambos", label: "Receitas + Despesas" },
  { id: "fatura", label: "Fatura de Cartão" },
  { id: "categoria", label: "Por Categoria e Subcategoria" },
  { id: "aportes", label: "Aportes de Investimentos" }
];

function nomeArquivoRelatorio(tipoRelatorio, dataIni, dataFim) {
  const periodo = (dataIni || dataFim) ? `_${dataIni || "inicio"}_a_${dataFim || "hoje"}` : "";
  return `relatorio-${tipoRelatorio}${periodo}`.replace(/\//g, "-");
}

/* ============================================================
   RELATÓRIO DE VEÍCULOS (PDF) — manutenções, documentos e/ou abastecimentos no período
   Um PDF com uma seção por tipo; as seções são separadas por uma linha pontilhada.
   OS ainda em aberto aparecem numa seção isolada ao final, só para informar (não entram nos totais).
   ============================================================ */
const TIPOS_REL_VEICULO = [
  { id: "todos", label: "Todos", titulo: "RELATÓRIO DE VEÍCULOS", arquivo: "veiculos" },
  { id: "manutencao", label: "Manutenção", titulo: "RELATÓRIO DE MANUTENÇÕES", arquivo: "manutencoes" },
  { id: "acessorios", label: "Acessórios", titulo: "RELATÓRIO DE ACESSÓRIOS", arquivo: "acessorios" },
  { id: "documentos", label: "Documentos", titulo: "RELATÓRIO DE DOCUMENTOS", arquivo: "documentos" },
  { id: "abastecimento", label: "Abastecimento", titulo: "RELATÓRIO DE ABASTECIMENTOS", arquivo: "abastecimentos" }
];
const SECOES_REL_VEICULO = [
  { id: "manutencao", titulo: "MANUTENÇÕES", nome: "Manutenções", cor: [42, 120, 214] },
  { id: "acessorios", titulo: "ACESSÓRIOS", nome: "Acessórios", cor: [46, 158, 107] },
  { id: "documentos", titulo: "DOCUMENTOS", nome: "Documentos", cor: [124, 92, 196] },
  { id: "abastecimento", titulo: "ABASTECIMENTOS", nome: "Abastecimentos", cor: [184, 134, 46] }
];

function nomeOrigemPagamento(db, pg) {
  if (!pg || !pg.origemId) return "";
  if (pg.origemTipo === "cartao") {
    const c = (db.cartoes || []).find((x) => x.id === pg.origemId);
    return c ? `${c.nome} (cartão)` : "";
  }
  const c = (db.contas || []).find((x) => x.id === pg.origemId);
  return c ? `${c.nomeConta} (conta)` : "";
}

/* Reúne o que entra no relatório. OS lançadas/registradas e abastecimentos compõem as seções e os totais;
   OS em aberto vão para a lista à parte (apenas informativa). */
function dadosRelatorioVeiculos(db, filtro, veiculoId, ini, fim) {
  const noPeriodo = (d) => !!d && (!ini || d >= ini) && (!fim || d <= fim);
  const quer = (id) => filtro === "todos" || filtro === id;
  const doVeiculo = (r) => !veiculoId || r.veiculoId === veiculoId;
  const porData = (a, b) => (a.data || "").localeCompare(b.data || "") || (Number(a.ref.km) || 0) - (Number(b.ref.km) || 0);
  const ordens = db.ordensServico || [];
  const deOS = (o) => ({ kind: "os", data: o.data, veiculoId: o.veiculoId, total: totalOS(o), ref: o });

  const secoes = SECOES_REL_VEICULO.filter((sc) => quer(sc.id)).map((sc) => {
    const regs = (sc.id === "abastecimento"
      ? (db.abastecimentos || []).filter((a) => noPeriodo(a.data)).map((a) => ({ kind: "abastecimento", data: a.data, veiculoId: a.veiculoId, total: Number(a.valorTotal) || 0, ref: a }))
      : ordens.filter((o) => (o.status === "lancada" || o.status === "registrada") && noPeriodo(o.data) && secaoDaOS(o) === sc.id).map(deOS)
    ).filter(doVeiculo).sort(porData);
    return { ...sc, regs, total: regs.reduce((s, r) => s + r.total, 0) };
  }).filter((sc) => sc.regs.length > 0);

  const abertas = ordens
    .filter((o) => o.status === "aberta" && noPeriodo(o.data) && quer(secaoDaOS(o)))
    .map(deOS).filter(doVeiculo).sort(porData);

  return {
    secoes, abertas,
    totalLancado: secoes.reduce((s, sc) => s + sc.total, 0),
    qtdLancados: secoes.reduce((s, sc) => s + sc.regs.length, 0),
    totalAbertas: abertas.reduce((s, r) => s + r.total, 0)
  };
}

async function gerarPdfRelatorioVeiculos({ db, filtro, veiculoId, ini, fim }) {
  const { jsPDF } = await import("jspdf");
  const cfg = TIPOS_REL_VEICULO.find((x) => x.id === filtro);
  const { secoes, abertas, totalLancado, qtdLancados, totalAbertas } = dadosRelatorioVeiculos(db, filtro, veiculoId, ini, fim);
  if (!secoes.length && !abertas.length) return;

  const doc = new jsPDF({ unit: "mm", format: "a4" });
  const W = doc.internal.pageSize.getWidth();
  const H = doc.internal.pageSize.getHeight();
  const M = 14;
  const larg = W - 2 * M;
  const azul = [42, 120, 214], cinza = [92, 91, 86], laranja = [235, 104, 52], ambar = [214, 158, 46];
  const veiculos = db.veiculos || [];
  const veiculoSel = veiculoId ? veiculos.find((v) => v.id === veiculoId) : null;
  const nomeVeiculo = (id) => veiculos.find((v) => v.id === id)?.nome || "Veículo removido";
  let y = 0;

  const novaPaginaSe = (h) => { if (y + h > H - 18) { doc.addPage(); y = 18; } };
  const tracejado = () => {
    doc.setDrawColor(130); doc.setLineWidth(0.3);
    doc.setLineDashPattern([0.7, 1.1], 0);
    doc.line(M, y, W - M, y);
    doc.setLineDashPattern([], 0);
  };
  const texto = (str, x, opts = {}) => {
    doc.setFont("helvetica", opts.bold ? "bold" : "normal");
    doc.setFontSize(opts.size || 9.5);
    doc.setTextColor(...(opts.cor || [20, 20, 20]));
    doc.text(str, x, y, opts.align ? { align: opts.align } : undefined);
  };

  /* ---- Cabeçalho ---- */
  doc.setFillColor(...azul); doc.rect(0, 0, W, 26, "F");
  doc.setTextColor(255); doc.setFont("helvetica", "bold"); doc.setFontSize(15);
  doc.text(cfg.titulo, M, 12);
  doc.setFont("helvetica", "normal"); doc.setFontSize(9.5);
  doc.text(`Período: ${dataBR(ini)} a ${dataBR(fim)}`, M, 20);
  doc.text(veiculoSel ? veiculoSel.nome : "Todos os veículos", W - M, 12, { align: "right" });
  doc.text(`${qtdLancados} registro${qtdLancados === 1 ? "" : "s"}${abertas.length ? ` + ${abertas.length} OS em aberto` : ""}`, W - M, 20, { align: "right" });

  /* ---- Total ---- */
  y = 36;
  texto("TOTAL NO PERÍODO", M, { size: 8, cor: cinza });
  y += 6;
  texto(fmtBRL(totalLancado), M, { size: 15, bold: true, cor: laranja });
  if (abertas.length) texto(`+ ${abertas.length} OS em aberto (só informativo, não somadas): ${fmtBRL(totalAbertas)}`, W - M, { size: 8.8, cor: cinza, align: "right" });
  y += 10;

  /* ---- Um registro (bloco) ---- */
  const desenharRegistro = (r, informativo) => {
    const o = r.ref;
    const pgNome = nomeOrigemPagamento(db, o.pagamento);
    const parcelas = Math.max(1, Number(o.pagamento?.parcelas) || 1);
    const larguraTexto = larg - 6 - 32;
    const linhas = [];
    const metas = [];
    if (r.kind === "abastecimento") {
      const preco = Number(o.precoLitro) > 0 ? Number(o.precoLitro) : (Number(o.litros) > 0 ? (Number(o.valorTotal) || 0) / Number(o.litros) : 0);
      if (o.descricao) linhas.push({ txt: o.descricao, semMarcador: true });
      metas.push(`Km ${Number(o.km || 0).toLocaleString("pt-BR")}`);
      metas.push(`${fmtDec(o.litros, 2)} L × R$ ${fmtDec(preco, 3)}/L`);
      if (o.grupoTransacoes || o.pagamento?.origemId) metas.push(`Pago com ${pgNome || "—"}${parcelas > 1 ? ` em ${parcelas}x de ${fmtBRL((Number(o.valorTotal) || 0) / parcelas)}` : " (à vista)"}`);
      else metas.push("Só registro (sem despesa lançada)");
    } else {
      (o.itens || []).forEach((it) => {
        const qtd = Number(it.qtd) || 0;
        const detalhe = qtd !== 1 ? `  (${String(qtd).replace(".", ",")} × ${fmtBRL(it.precoUnit)})` : "";
        linhas.push({ txt: `${it.item || "Item"}${it.descricao ? ` — ${it.descricao}` : ""}${detalhe}`, valor: totalItemOS(it) });
      });
      if (Number(o.km) > 0) metas.push(`Km ${Number(o.km).toLocaleString("pt-BR")}`);
      if (o.oficina) metas.push(`${o.tipo === "Documento" ? "Órgão" : "Oficina"}: ${o.oficina}`);
      if (informativo) metas.push("Em aberto — ainda não lançada nas despesas");
      else if (o.semFinanceiro) metas.push(`Só registro (sem despesa lançada)${pgNome ? ` · ${pgNome}` : ""}`);
      else if (pgNome) metas.push(`Pago com ${pgNome}${parcelas > 1 ? ` em ${parcelas}x de ${fmtBRL(r.total / parcelas)}` : " (à vista)"}`);
    }
    const linhasQ = linhas.map((l) => ({ ...l, partes: doc.splitTextToSize(l.semMarcador ? l.txt : `• ${l.txt}`, larguraTexto) }));
    const metaP = metas.length ? doc.splitTextToSize(metas.join("   ·   "), larg - 6) : [];
    const obsP = r.kind === "os" && o.observacao ? doc.splitTextToSize(`Obs.: ${o.observacao}`, larg - 6).slice(0, 4) : [];
    const altura = 6 + linhasQ.reduce((s, l) => s + l.partes.length * 4.4, 0) + metaP.length * 4.1 + obsP.length * 4.1 + 4;
    novaPaginaSe(altura);

    texto(dataBR(r.data), M + 2, { size: 10.5, bold: true });
    texto(r.kind === "abastecimento" ? (o.combustivel || "") : `${fmtNumeroOS(o.numero)}${informativo ? " · ABERTA" : ""}`, M + 26, { size: 9.2, cor: cinza });
    texto(nomeVeiculo(r.veiculoId), M + 62, { size: 9.5, bold: true, cor: [60, 60, 60] });
    texto(fmtBRL(r.total), W - M - 2, { size: 10.5, bold: true, cor: informativo ? cinza : laranja, align: "right" });
    y += 5.4;
    linhasQ.forEach((l) => {
      l.partes.forEach((p, i) => {
        texto(i === 0 ? p : `  ${p}`, M + 4, { size: 9.5 });
        if (i === 0 && l.valor != null) texto(fmtBRL(l.valor), W - M - 2, { size: 9.5, cor: informativo ? cinza : [20, 20, 20], align: "right" });
        y += 4.4;
      });
    });
    metaP.forEach((p) => { texto(p, M + 4, { size: 8.6, cor: cinza }); y += 4.1; });
    obsP.forEach((p) => { texto(p, M + 4, { size: 8.6, cor: cinza }); y += 4.1; });
    y += 3.6; // respiro entre registros (sem linha: o pontilhado separa só os tipos)
  };

  /* ---- Faixa de título da seção ---- */
  const cabecalhoSecao = ({ titulo, cor, fundo, direita, corDireita, subLinhas }) => {
    novaPaginaSe(8 + 24 + (subLinhas ? subLinhas.length * 4.4 : 0));
    doc.setFillColor(...fundo); doc.rect(M, y - 5, larg, 8, "F");
    doc.setFillColor(...cor); doc.rect(M, y - 5, 1.8, 8, "F");
    texto(titulo, M + 5, { size: 10.5, bold: true });
    texto(direita, W - M - 2, { size: 10, bold: true, cor: corDireita, align: "right" });
    y += 7.5;
    (subLinhas || []).forEach((l) => { texto(l, M + 5, { size: 8.6, cor: cinza }); y += 4.4; });
    y += 1.5;
  };

  /* ---- Seções por tipo, separadas por linha pontilhada ---- */
  secoes.forEach((sc) => {
    const sub = [];
    if (sc.id === "abastecimento") {
      const litros = sc.regs.reduce((s, r) => s + (Number(r.ref.litros) || 0), 0);
      if (litros > 0) sub.push(`${fmtLitros(litros)} abastecidos · preço médio ${fmtBRL(sc.total / litros)} por litro`);
    }
    cabecalhoSecao({ titulo: `${sc.titulo}  (${sc.regs.length})`, cor: sc.cor, fundo: [238, 240, 237], direita: fmtBRL(sc.total), corDireita: laranja, subLinhas: sub });
    sc.regs.forEach((r) => desenharRegistro(r, false));
    y += 0.5;
    tracejado(); // separa este tipo do próximo
    y += 8;
  });

  /* ---- OS em aberto: isoladas, só informativo ---- */
  if (abertas.length) {
    const aviso = doc.splitTextToSize("Apenas informativo: estas ordens ainda não foram lançadas nas despesas e não entram nos totais deste relatório.", larg - 8);
    cabecalhoSecao({ titulo: `OS EM ABERTO — NÃO LANÇADAS NAS DESPESAS  (${abertas.length})`, cor: ambar, fundo: [255, 245, 220], direita: `previsto ${fmtBRL(totalAbertas)}`, corDireita: cinza, subLinhas: aviso });
    abertas.forEach((r) => desenharRegistro(r, true));
    y += 2;
  }

  /* ---- Resumo final ---- */
  if (secoes.length > 1 || abertas.length) {
    novaPaginaSe(16 + (secoes.length + 2) * 6);
    texto("RESUMO", M, { size: 9, bold: true, cor: cinza });
    y += 6;
    secoes.forEach((sc) => {
      texto(sc.nome, M + 2, { size: 10 });
      texto(`${sc.regs.length} reg.`, W - M - 40, { size: 9, cor: cinza, align: "right" });
      texto(fmtBRL(sc.total), W - M - 2, { size: 10, bold: true, align: "right" });
      y += 5.6;
    });
    y += 2;
    doc.setDrawColor(60); doc.setLineWidth(0.3); doc.line(M, y - 4.6, W - M, y - 4.6);
    texto("TOTAL LANÇADO", M + 2, { size: 10.5, bold: true });
    texto(fmtBRL(totalLancado), W - M - 2, { size: 11, bold: true, cor: laranja, align: "right" });
    y += 6;
    if (abertas.length) {
      texto("OS em aberto (informativo, não somado)", M + 2, { size: 9.2, cor: cinza });
      texto(`${abertas.length} OS`, W - M - 40, { size: 9, cor: cinza, align: "right" });
      texto(fmtBRL(totalAbertas), W - M - 2, { size: 9.5, cor: cinza, align: "right" });
    }
  }

  /* ---- Rodapé em todas as páginas ---- */
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i);
    doc.setFont("helvetica", "normal"); doc.setFontSize(8); doc.setTextColor(150);
    doc.text(`Orçamento Familiar · gerado em ${new Date().toLocaleString("pt-BR")}`, M, H - 8);
    doc.text(`${i}/${n}`, W - M, H - 8, { align: "right" });
  }

  const nomeVeic = veiculoSel ? `_${nomeArquivoSeguro(veiculoSel.nome).replace(/_+/g, "-").toLowerCase()}` : "";
  doc.save(`relatorio-${cfg.arquivo}${nomeVeic}_${ini}_a_${fim}.pdf`);
}

/* Cartão "Relatório de veículos" dentro de Relatórios */
function RelatorioVeiculosCard({ t, db }) {
  const [filtro, setFiltro] = useState("todos");
  const [veiculoId, setVeiculoId] = useState("");
  const [ini, setIni] = useState(primeiroDiaMesAtualISO());
  const [fim, setFim] = useState(ultimoDiaMesAtualISO());
  const [gerando, setGerando] = useState(false);
  const [erro, setErro] = useState("");

  const veiculos = ordenarPorNome(db.veiculos || []);
  const dados = dadosRelatorioVeiculos(db, filtro, veiculoId, ini, fim);
  const temConteudo = dados.secoes.length > 0 || dados.abertas.length > 0;
  const podeExportar = temConteudo && !gerando && !!ini && !!fim;
  const cfg = TIPOS_REL_VEICULO.find((x) => x.id === filtro);

  const exportar = async () => {
    setGerando(true); setErro("");
    try { await gerarPdfRelatorioVeiculos({ db, filtro, veiculoId, ini, fim }); }
    catch (e) { console.error(e); setErro("Não foi possível gerar o PDF. Tente novamente."); }
    finally { setGerando(false); }
  };
  const inputData = { ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto", minWidth: 134, flexShrink: 0 };

  return (
    <div className="no-print" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 16 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 4 }}>
        <Car size={16} color={t.primary} />
        <div className="display" style={{ fontSize: 14.5, fontWeight: 700 }}>Relatório de veículos</div>
      </div>
      <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 14 }}>PDF com manutenções, documentos e abastecimentos no período, uma seção por tipo.</div>

      <div style={{ fontSize: 11, fontWeight: 600, color: t.textMuted, marginBottom: 6 }}>O que incluir no PDF</div>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 14 }}>
        {TIPOS_REL_VEICULO.map((op) => (
          <button key={op.id} onClick={() => setFiltro(op.id)} style={{ padding: "7px 14px", borderRadius: 9, border: `1px solid ${filtro === op.id ? t.primary : t.border}`, background: filtro === op.id ? `${t.primary}18` : "transparent", color: filtro === op.id ? t.primary : t.text, fontWeight: 600, fontSize: 12.5 }}>{op.label}</button>
        ))}
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: 14 }}>
        <select value={veiculoId} onChange={(e) => setVeiculoId(e.target.value)} style={{ ...inputData, minWidth: 170 }}>
          <option value="">Todos os veículos</option>
          {veiculos.map((v) => <option key={v.id} value={v.id}>{v.nome}</option>)}
        </select>
        <span style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, color: t.textMuted, fontWeight: 600, marginLeft: 6 }}><Calendar size={13} /> Período:</span>
        <InputData value={ini} onCommit={(v) => { if (v && v.slice(0, 7) !== (ini || "").slice(0, 7)) setFim(fimDoMesISO(v)); setIni(v); }} onBlurAjuste={() => { if (ini && fim && ini > fim) setFim(fimDoMesISO(ini)); }} style={inputData} />
        <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
        <InputData value={fim} onCommit={setFim} onBlurAjuste={() => { if (ini && fim && fim < ini) setIni(inicioDoMesISO(fim)); }} style={inputData} />
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 14, flexWrap: "wrap" }}>
        <button disabled={!podeExportar} onClick={exportar} style={{ ...btnPrimary(t), opacity: podeExportar ? 1 : 0.5 }}>
          <Printer size={15} /> {gerando ? "Gerando PDF…" : `Exportar PDF · ${cfg.label}`}
        </button>
        <span style={{ fontSize: 12.5, color: t.textMuted }}>
          {!temConteudo ? "Nenhum registro neste período." : (<>
            {dados.secoes.map((sc, i) => <span key={sc.id}>{i > 0 ? " · " : ""}{sc.nome} <strong style={{ color: t.text }}>{sc.regs.length}</strong></span>)}
            {dados.secoes.length > 0 && <> — <strong className="mono" style={{ color: t.text }}>{fmtBRL(dados.totalLancado)}</strong></>}
            {dados.abertas.length > 0 && <span style={{ color: t.accent }}>{dados.secoes.length > 0 ? " · " : ""}{dados.abertas.length} OS em aberto (informativo)</span>}
          </>)}
        </span>
      </div>
      {erro && <p style={{ fontSize: 11.5, color: t.danger, marginTop: 8 }}>{erro}</p>}
      {(filtro === "todos" || filtro !== "abastecimento") && <p style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>As OS ainda em aberto entram numa seção separada no fim do PDF, só para informar — não são somadas ao total.</p>}
    </div>
  );
}

const RelatoriosView = React.memo(function RelatoriosView({ t, db }) {
  const [tipoRelatorio, setTipoRelatorio] = useState("ambos");
  const [cartaoId, setCartaoId] = useState("");
  const [ativoIdRelatorio, setAtivoIdRelatorio] = useState(""); // "" = todos os ativos
  const [dataIni, setDataIni] = useState(primeiroDiaMesAtualISO());
  const [dataFim, setDataFim] = useState(ultimoDiaMesAtualISO());
  // Mantém o período sempre válido: se o "de" avançar para depois do "até" (ex.: trocou o mês do início
  // e o fim ficou para trás), empurra o "até" para o fim do mês do "de" — e vice-versa — em vez de deixar
  // o intervalo invertido/vazio silenciosamente.

  const cartoesAtivos = (db.cartoes || []).filter((c) => c.status === "ativo");
  const contasAtivas = db.contas.filter((c) => c.status === "ativo");
  const ativosInvestimento = db.ativos || [];

  const base = (db.transacoes || [])
    .filter((tx) => tx.status !== "cancelado")
    // Exclui o débito "PAGAMENTO DE FATURA DE CARTÃO": ele já representa, num único lançamento, o total das
    // despesas de cartão quitadas — contá-lo junto com essas despesas dobraria o valor no relatório.
    .filter((tx) => !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura))
    .filter((tx) => !dataIni || (tx.data && tx.data >= dataIni))
    .filter((tx) => !dataFim || (tx.data && tx.data <= dataFim));

  const transacoesFiltradas = (() => {
    if (tipoRelatorio === "receitas") return base.filter((tx) => tx.tipo === "Receita");
    if (tipoRelatorio === "despesas") return base.filter((tx) => tx.tipo === "Despesa");
    if (tipoRelatorio === "fatura") return base.filter((tx) => tx.tipo === "Despesa" && tx.origemTipo === "cartao" && tx.origemId === cartaoId);
    return base; // ambos e categoria usam a base completa (categoria agrupa depois)
  })();

  const totalReceitas = transacoesFiltradas.filter((tx) => tx.tipo === "Receita").reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const totalDespesas = transacoesFiltradas.filter((tx) => tx.tipo === "Despesa").reduce((s, tx) => s + (Number(tx.valor) || 0), 0);

  // Agrupamento por categoria/subcategoria (para o tipo "categoria" e também disponível como base do relatório de fatura/despesas)
  const gruposCategoria = (() => {
    const mapa = new Map();
    transacoesFiltradas.forEach((tx) => {
      const catNome = categoriaNome(db, tx) || "Sem categoria";
      const subNome = subcategoriaNome(db, tx) || "—";
      const chave = `${tx.tipo}|${catNome}`;
      if (!mapa.has(chave)) mapa.set(chave, { tipo: tx.tipo, categoria: catNome, subcategorias: new Map(), total: 0 });
      const grupo = mapa.get(chave);
      grupo.total += Number(tx.valor) || 0;
      grupo.subcategorias.set(subNome, (grupo.subcategorias.get(subNome) || 0) + (Number(tx.valor) || 0));
    });
    return Array.from(mapa.values()).sort((a, b) => b.total - a.total);
  })();

  const nomeCartaoSelecionado = cartoesAtivos.find((c) => c.id === cartaoId)?.nome || "";

  const podeGerar = tipoRelatorio !== "fatura" || cartaoId;

  // Aportes/resgates de investimentos — filtrados por ativo e período
  const movimentosAportesFiltrados = (() => {
    const ativosParaListar = ativoIdRelatorio ? ativosInvestimento.filter((a) => a.id === ativoIdRelatorio) : ativosInvestimento;
    const linhas = [];
    ativosParaListar.forEach((a) => {
      (a.movimentos || []).forEach((m) => {
        if (!m.data) return;
        if (dataIni && m.data < dataIni) return;
        if (dataFim && m.data > dataFim) return;
        linhas.push({ data: m.data, ativo: a.nome, classe: a.tipo, tipo: m.tipo, valor: Number(m.valor) || 0 });
      });
    });
    return linhas.sort((x, y) => (x.data || "").localeCompare(y.data || ""));
  })();
  const totalAportes = movimentosAportesFiltrados.filter((m) => m.tipo === "aporte").reduce((s, m) => s + m.valor, 0);
  const totalResgates = movimentosAportesFiltrados.filter((m) => m.tipo === "resgate").reduce((s, m) => s + m.valor, 0);

  // Agrupa os aportes/resgates por classe de ativo, com o somatório líquido (aportes − resgates) de cada classe
  const aportesPorClasse = (() => {
    const mapa = new Map();
    movimentosAportesFiltrados.forEach((m) => {
      if (!mapa.has(m.classe)) mapa.set(m.classe, []);
      mapa.get(m.classe).push(m);
    });
    return Array.from(mapa.entries())
      .map(([classe, linhas]) => ({
        classe,
        linhas: linhas.slice().sort((a, b) => (a.data || "").localeCompare(b.data || "")),
        totalClasse: linhas.reduce((s, m) => s + (m.tipo === "aporte" ? m.valor : -m.valor), 0)
      }))
      .sort((a, b) => a.classe.localeCompare(b.classe));
  })();

  const linhasFlat = () => transacoesFiltradas
    .slice()
    .sort((a, b) => (a.data || "").localeCompare(b.data || ""))
    .map((tx) => ({
      Data: dataBR(tx.data),
      Tipo: tx.tipo,
      Descrição: tx.descricao,
      Categoria: categoriaNome(db, tx) || "",
      Subcategoria: subcategoriaNome(db, tx) || "",
      Origem: origemNome(db, tx),
      Status: tx.status === "concluido" ? (tx.tipo === "Receita" ? "Recebida" : "Paga") : (tx.status === "pendente" ? "Pendente" : "Cancelada"),
      Valor: Number(tx.valor) || 0
    }));

  const exportarExcel = () => {
    const wb = XLSX.utils.book_new();
    if (tipoRelatorio === "aportes") {
      const linhas = [];
      aportesPorClasse.forEach((g) => {
        linhas.push({ Data: "", Ativo: "", Classe: g.classe, Tipo: "SUBTOTAL DA CLASSE", Valor: g.totalClasse });
        g.linhas.forEach((m) => {
          linhas.push({ Data: dataBR(m.data), Ativo: m.ativo, Classe: m.classe, Tipo: m.tipo === "aporte" ? "Aporte" : "Resgate", Valor: m.valor });
        });
      });
      linhas.push({ Data: "", Ativo: "", Classe: "", Tipo: "TOTAL APORTADO", Valor: totalAportes });
      linhas.push({ Data: "", Ativo: "", Classe: "", Tipo: "TOTAL RESGATADO", Valor: totalResgates });
      const ws = XLSX.utils.json_to_sheet(linhas);
      XLSX.utils.book_append_sheet(wb, ws, "Aportes");
    } else if (tipoRelatorio === "categoria") {
      const linhas = [];
      gruposCategoria.forEach((g) => {
        linhas.push({ Tipo: g.tipo, Categoria: g.categoria, Subcategoria: "", Valor: g.total });
        Array.from(g.subcategorias.entries()).forEach(([sub, valor]) => {
          linhas.push({ Tipo: "", Categoria: "", Subcategoria: `  ${sub}`, Valor: valor });
        });
      });
      linhas.push({ Tipo: "", Categoria: "", Subcategoria: "TOTAL RECEITAS", Valor: totalReceitas });
      linhas.push({ Tipo: "", Categoria: "", Subcategoria: "TOTAL DESPESAS", Valor: totalDespesas });
      const ws = XLSX.utils.json_to_sheet(linhas);
      XLSX.utils.book_append_sheet(wb, ws, "Por Categoria");
    } else {
      const ws = XLSX.utils.json_to_sheet(linhasFlat());
      XLSX.utils.book_append_sheet(wb, ws, "Relatório");
    }
    XLSX.writeFile(wb, `${nomeArquivoRelatorio(tipoRelatorio, dataIni, dataFim)}.xlsx`);
  };

  const exportarPDF = () => {
    const esc = (v) => String(v ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const titulo = `${TIPOS_RELATORIO.find((o) => o.id === tipoRelatorio)?.label || "Relatório"}${tipoRelatorio === "fatura" && nomeCartaoSelecionado ? ` — ${esc(nomeCartaoSelecionado)}` : ""}`;
    const periodo = `Período: ${dataIni ? dataBR(dataIni) : "início"} até ${dataFim ? dataBR(dataFim) : "hoje"}`;

    let corpoTabela;
    if (tipoRelatorio === "aportes") {
      const linhasHtml = aportesPorClasse.map((g) => {
        const linhaClasse = `<tr><td colspan="4" style="font-weight:700;background:#ddd">${esc(g.classe)}</td><td style="text-align:right;font-weight:700;background:#ddd">${esc(fmtBRL(g.totalClasse))}</td></tr>`;
        const linhas = g.linhas.map((m) =>
          `<tr><td>${esc(dataBR(m.data))}</td><td>${esc(m.ativo)}</td><td>${esc(m.classe)}</td><td>${esc(m.tipo === "aporte" ? "Aporte" : "Resgate")}</td><td style="text-align:right">${esc(fmtBRL(m.valor))}</td></tr>`
        ).join("");
        return linhaClasse + linhas;
      }).join("");
      corpoTabela = `<table><thead><tr><th>Data</th><th>Ativo</th><th>Classe</th><th>Tipo</th><th style="text-align:right">Valor</th></tr></thead><tbody>${linhasHtml}</tbody></table>`;
    } else if (tipoRelatorio === "categoria") {
      const linhasHtml = gruposCategoria.map((g) => {
        const linhaPrincipal = `<tr><td style="font-weight:700">${esc(g.tipo)}</td><td style="font-weight:700">${esc(g.categoria)}</td><td style="text-align:right;font-weight:700">${esc(fmtBRL(g.total))}</td></tr>`;
        const subs = Array.from(g.subcategorias.entries()).map(([sub, valor]) =>
          `<tr><td></td><td style="padding-left:22px;color:#666">${esc(sub)}</td><td style="text-align:right;color:#666">${esc(fmtBRL(valor))}</td></tr>`
        ).join("");
        return linhaPrincipal + subs;
      }).join("");
      corpoTabela = `<table><thead><tr><th>Tipo</th><th>Categoria / Subcategoria</th><th style="text-align:right">Valor</th></tr></thead><tbody>${linhasHtml}</tbody></table>`;
    } else {
      const linhasHtml = linhasFlat().map((r) =>
        `<tr><td>${esc(r.Data)}</td><td>${esc(r.Descrição)}</td><td>${esc(r.Categoria)}</td><td>${esc(r.Subcategoria)}</td><td>${esc(r.Origem)}</td><td>${esc(r.Status)}</td><td style="text-align:right">${esc(fmtBRL(r.Valor))}</td></tr>`
      ).join("");
      corpoTabela = `<table><thead><tr><th>Data</th><th>Descrição</th><th>Categoria</th><th>Subcategoria</th><th>Origem</th><th>Status</th><th style="text-align:right">Valor</th></tr></thead><tbody>${linhasHtml}</tbody></table>`;
    }

    const totaisHtml = tipoRelatorio === "aportes" ? `
      <div><span style="color:#666;font-size:11px">Total Aportado</span><div style="font-size:16px;font-weight:700;color:#2A78D6">${esc(fmtBRL(totalAportes))}</div></div>
      <div><span style="color:#666;font-size:11px">Total Resgatado</span><div style="font-size:16px;font-weight:700;color:#EB6834">${esc(fmtBRL(totalResgates))}</div></div>
    ` : `
      ${tipoRelatorio !== "despesas" && tipoRelatorio !== "fatura" ? `<div><span style="color:#666;font-size:11px">Total Receitas</span><div style="font-size:16px;font-weight:700;color:#2A78D6">${esc(fmtBRL(totalReceitas))}</div></div>` : ""}
      ${tipoRelatorio !== "receitas" ? `<div><span style="color:#666;font-size:11px">Total Despesas</span><div style="font-size:16px;font-weight:700;color:#EB6834">${esc(fmtBRL(totalDespesas))}</div></div>` : ""}
    `;

    const html = `<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8" />
<title>${esc(titulo)}</title>
<style>
  body { font-family: Arial, Helvetica, sans-serif; padding: 28px; color: #111; }
  h1 { font-size: 18px; margin: 0 0 4px; }
  .periodo { font-size: 12px; color: #666; margin-bottom: 18px; }
  .totais { display: flex; gap: 28px; margin-bottom: 18px; }
  table { width: 100%; border-collapse: collapse; font-size: 11.5px; }
  th, td { border: 1px solid #ccc; padding: 6px 8px; text-align: left; }
  th { background: #f3f3f3; }
  .rodape { margin-top: 20px; font-size: 10px; color: #999; }
  @media print { body { padding: 0; } }
</style></head>
<body>
  <h1>${esc(titulo)}</h1>
  <div class="periodo">${esc(periodo)}</div>
  <div class="totais">${totaisHtml}</div>
  ${corpoTabela}
  <div class="rodape">Gerado em ${esc(new Date().toLocaleString("pt-BR"))}</div>
  <script>window.onload = function () { window.print(); };</script>
</body></html>`;

    const blob = new Blob([html], { type: "text/html" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${nomeArquivoRelatorio(tipoRelatorio, dataIni, dataFim)}.html`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  };

  return (
    <div>
      <RelatorioVeiculosCard t={t} db={db} />
      <div className="no-print" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 16 }}>
        <SectionTitle t={t} title="Gerar Relatório" icon={FileText} />

        <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginBottom: 14 }}>
          {TIPOS_RELATORIO.map((op) => (
            <button key={op.id} onClick={() => setTipoRelatorio(op.id)} style={{ padding: "8px 14px", borderRadius: 9, border: `1px solid ${tipoRelatorio === op.id ? t.primary : t.border}`, background: tipoRelatorio === op.id ? `${t.primary}18` : "transparent", color: tipoRelatorio === op.id ? t.primary : t.text, fontWeight: 600, fontSize: 12.5 }}>
              {op.label}
            </button>
          ))}
        </div>

        {tipoRelatorio === "fatura" && (
          <div style={{ maxWidth: 320, marginBottom: 14 }}>
            <Field label="Cartão" t={t} icon={<CreditCard size={14} />}>
              <select value={cartaoId} onChange={(e) => setCartaoId(e.target.value)} style={selectStyle(t)}>
                <option value="">Selecione…</option>
                {cartoesAtivos.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
              </select>
            </Field>
            {cartoesAtivos.length === 0 && <p style={{ fontSize: 11, color: t.textMuted }}>Nenhum cartão cadastrado ainda — cadastre em "Contas" → aba Cartões.</p>}
          </div>
        )}

        {tipoRelatorio === "aportes" && (
          <div style={{ maxWidth: 320, marginBottom: 14 }}>
            <Field label="Ativo" t={t} icon={<TrendingUp size={14} />}>
              <select value={ativoIdRelatorio} onChange={(e) => setAtivoIdRelatorio(e.target.value)} style={selectStyle(t)}>
                <option value="">Todos os ativos</option>
                {ativosInvestimento.map((a) => <option key={a.id} value={a.id}>{a.nome} ({a.tipo})</option>)}
              </select>
            </Field>
            {ativosInvestimento.length === 0 && <p style={{ fontSize: 11, color: t.textMuted }}>Nenhum ativo cadastrado ainda — cadastre em "Investimentos".</p>}
          </div>
        )}

        <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: 16 }}>
          <span style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, color: t.textMuted, fontWeight: 600 }}><Calendar size={13} /> Período:</span>
          <InputData value={dataIni} onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIni || "").slice(0, 7)) setDataFim(fimDoMesISO(v)); setDataIni(v); }} onBlurAjuste={() => { if (dataIni && dataFim && dataIni > dataFim) setDataFim(fimDoMesISO(dataIni)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto", minWidth: 134, flexShrink: 0 }} />
          <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
          <InputData value={dataFim} onCommit={setDataFim} onBlurAjuste={() => { if (dataIni && dataFim && dataFim < dataIni) setDataIni(inicioDoMesISO(dataFim)); }} style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto", minWidth: 134, flexShrink: 0 }} />
          {(dataIni || dataFim) && (
            <button onClick={() => { setDataIni(""); setDataFim(""); }} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600 }}>
              <X size={12} /> limpar
            </button>
          )}
        </div>

        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <button disabled={!podeGerar} onClick={exportarExcel} style={{ ...btnPrimary(t), opacity: podeGerar ? 1 : 0.5 }}>
            <FileSpreadsheet size={15} /> Exportar Excel
          </button>
          <button disabled={!podeGerar} onClick={exportarPDF} style={{ ...btnGhost(t), opacity: podeGerar ? 1 : 0.5, fontWeight: 600 }}>
            <Printer size={15} /> Exportar PDF
          </button>
        </div>
        {!podeGerar && <p style={{ fontSize: 11, color: t.danger, marginTop: 8 }}>Selecione um cartão para gerar a fatura.</p>}
        <p style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>"Exportar PDF" baixa um arquivo pronto para impressão. Abra-o e escolha "Salvar como PDF" na tela de impressão do seu navegador/celular.</p>
      </div>

      <div className="print-area" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <div style={{ marginBottom: 14 }}>
          <div className="display" style={{ fontSize: 16, fontWeight: 700 }}>
            {TIPOS_RELATORIO.find((o) => o.id === tipoRelatorio)?.label}{tipoRelatorio === "fatura" && nomeCartaoSelecionado ? ` — ${nomeCartaoSelecionado}` : ""}
          </div>
          <div style={{ fontSize: 12, color: t.textMuted }}>
            Período: {dataIni ? dataBR(dataIni) : "início"} até {dataFim ? dataBR(dataFim) : "hoje"}
          </div>
        </div>

        <div style={{ display: "flex", gap: 20, marginBottom: 16, flexWrap: "wrap" }}>
          {tipoRelatorio === "aportes" ? (
            <>
              <div><span style={{ fontSize: 11.5, color: t.textMuted }}>Total Aportado</span><div className="mono" style={{ fontSize: 16, fontWeight: 700, color: t.primary }}>{fmtBRL(totalAportes)}</div></div>
              <div><span style={{ fontSize: 11.5, color: t.textMuted }}>Total Resgatado</span><div className="mono" style={{ fontSize: 16, fontWeight: 700, color: t.danger }}>{fmtBRL(totalResgates)}</div></div>
              <div><span style={{ fontSize: 11.5, color: t.textMuted }}>Líquido</span><div className="mono" style={{ fontSize: 16, fontWeight: 700 }}>{fmtBRL(totalAportes - totalResgates)}</div></div>
            </>
          ) : (
            <>
              {tipoRelatorio !== "despesas" && tipoRelatorio !== "fatura" && (
                <div><span style={{ fontSize: 11.5, color: t.textMuted }}>Total Receitas</span><div className="mono" style={{ fontSize: 16, fontWeight: 700, color: t.primary }}>{fmtBRL(totalReceitas)}</div></div>
              )}
              {tipoRelatorio !== "receitas" && (
                <div><span style={{ fontSize: 11.5, color: t.textMuted }}>Total Despesas</span><div className="mono" style={{ fontSize: 16, fontWeight: 700, color: t.danger }}>{fmtBRL(totalDespesas)}</div></div>
              )}
            </>
          )}
        </div>

        {tipoRelatorio === "aportes" ? (
          movimentosAportesFiltrados.length === 0 ? <EmptyState t={t} text="Nenhum aporte ou resgate encontrado para esse filtro." /> : (
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                <thead>
                  <tr style={{ textAlign: "left", color: t.textMuted }}>
                    <th style={thStyle}>Data</th><th style={thStyle}>Ativo</th><th style={thStyle}>Classe</th><th style={thStyle}>Tipo</th><th style={{ ...thStyle, textAlign: "right" }}>Valor</th>
                  </tr>
                </thead>
                <tbody>
                  {aportesPorClasse.map((g) => (
                    <React.Fragment key={g.classe}>
                      <tr>
                        <td colSpan={4} style={{ padding: "8px 10px", background: t.surfaceAlt, fontWeight: 700, fontSize: 12, borderTop: `1px solid ${t.border}`, borderBottom: `1px solid ${t.border}` }}>{g.classe}</td>
                        <td className="mono" style={{ padding: "8px 10px", background: t.surfaceAlt, fontWeight: 700, fontSize: 12, textAlign: "right", borderTop: `1px solid ${t.border}`, borderBottom: `1px solid ${t.border}` }}>{fmtBRL(g.totalClasse)}</td>
                      </tr>
                      {g.linhas.map((m, i) => (
                        <tr key={i}>
                          <td className="mono" style={tdStyle(t)}>{dataBR(m.data)}</td>
                          <td style={tdStyle(t)}>{m.ativo}</td>
                          <td style={tdStyle(t)}>{m.classe}</td>
                          <td style={tdStyle(t)}>{m.tipo === "aporte" ? "Aporte" : "Resgate"}</td>
                          <td className="mono" style={{ ...tdStyle(t), textAlign: "right", fontWeight: 600, color: m.tipo === "aporte" ? t.primary : t.danger }}>{fmtBRL(m.valor)}</td>
                        </tr>
                      ))}
                    </React.Fragment>
                  ))}
                </tbody>
              </table>
            </div>
          )
        ) : tipoRelatorio === "categoria" ? (
          gruposCategoria.length === 0 ? <EmptyState t={t} text="Nenhum lançamento encontrado nesse período." /> : (
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                <thead>
                  <tr style={{ textAlign: "left", color: t.textMuted }}>
                    <th style={thStyle}>Tipo</th><th style={thStyle}>Categoria / Subcategoria</th><th style={{ ...thStyle, textAlign: "right" }}>Valor</th>
                  </tr>
                </thead>
                <tbody>
                  {gruposCategoria.map((g) => (
                    <React.Fragment key={`${g.tipo}-${g.categoria}`}>
                      <tr>
                        <td style={{ ...tdStyle(t), fontWeight: 700 }}>{g.tipo}</td>
                        <td style={{ ...tdStyle(t), fontWeight: 700 }}>{g.categoria}</td>
                        <td className="mono" style={{ ...tdStyle(t), textAlign: "right", fontWeight: 700, color: g.tipo === "Receita" ? t.primary : t.danger }}>{fmtBRL(g.total)}</td>
                      </tr>
                      {Array.from(g.subcategorias.entries()).map(([sub, valor]) => (
                        <tr key={sub}>
                          <td style={tdStyle(t)}></td>
                          <td style={{ ...tdStyle(t), paddingLeft: 22, color: t.textMuted }}>{sub}</td>
                          <td className="mono" style={{ ...tdStyle(t), textAlign: "right", color: t.textMuted }}>{fmtBRL(valor)}</td>
                        </tr>
                      ))}
                    </React.Fragment>
                  ))}
                </tbody>
              </table>
            </div>
          )
        ) : (
          transacoesFiltradas.length === 0 ? <EmptyState t={t} text="Nenhum lançamento encontrado para esse filtro." /> : (
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                <thead>
                  <tr style={{ textAlign: "left", color: t.textMuted }}>
                    <th style={thStyle}>Data</th><th style={thStyle}>Descrição</th><th style={thStyle}>Categoria</th><th style={thStyle}>Subcategoria</th><th style={thStyle}>Origem</th><th style={thStyle}>Status</th><th style={{ ...thStyle, textAlign: "right" }}>Valor</th>
                  </tr>
                </thead>
                <tbody>
                  {linhasFlat().map((r, i) => (
                    <tr key={i}>
                      <td className="mono" style={tdStyle(t)}>{r.Data}</td>
                      <td style={tdStyle(t)}>{r.Descrição}</td>
                      <td style={tdStyle(t)}>{r.Categoria}</td>
                      <td style={tdStyle(t)}>{r.Subcategoria}</td>
                      <td style={tdStyle(t)}>{r.Origem}</td>
                      <td style={tdStyle(t)}>{r.Status}</td>
                      <td className="mono" style={{ ...tdStyle(t), textAlign: "right", color: r.Tipo === "Receita" ? t.primary : t.danger, fontWeight: 600 }}>{fmtBRL(r.Valor)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )
        )}
      </div>
    
    </div>
  );
});

/* ============================================================
   INVESTIMENTOS
   ============================================================ */
const TIPOS_ATIVO = ["Renda Fixa", "Tesouro Direto", "FIIs", "Ações", "Stocks", "Criptomoedas", "ETF Internacional"];
const ICONE_TIPO_ATIVO = {
  "Renda Fixa": PiggyBank,
  "Tesouro Direto": ShieldCheck,
  "FIIs": Landmark,
  "Ações": BarChart3,
  "Stocks": LineChartIcon,
  "Criptomoedas": Coins,
  "ETF Internacional": DollarSign
};

function CardIndice({ t, icon: Icon, titulo, valor, sufixo, dataRef, onEditar }) {
  return (
    <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "14px 16px", boxShadow: t.shadow }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
        <span style={{ fontSize: 12, color: t.textMuted, fontWeight: 600 }}>{titulo}</span>
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
          <div style={{ width: 26, height: 26, borderRadius: 7, background: `${t.primary}18`, display: "flex", alignItems: "center", justifyContent: "center" }}>
            <Icon size={13} color={t.primary} />
          </div>
          <button onClick={onEditar} title="Atualizar valor" style={{ background: "none", border: "none", color: t.textMuted, display: "flex" }}><Pencil size={12} /></button>
        </div>
      </div>
      <div className="mono" style={{ fontSize: 19, fontWeight: 700 }}>{valor}{sufixo || ""}</div>
      <div style={{ fontSize: 10, color: t.textMuted, marginTop: 2 }}>ref. {dataBR(dataRef)}</div>
    </div>
  );
}

/* ============================================================
   ANALISTA FINANCEIRO — módulo de análise avançada
   Lê os mesmos dados de "Transações" (db.transacoes/contas/cartões/categorias):
   os filtros abaixo só recortam o que aparece NESTA tela — nada aqui altera o
   restante do sistema, e qualquer lançamento novo em Transações já entra na
   próxima renderização deste painel automaticamente.
   ============================================================ */
function origemChave(tx) {
  return `${tx.origemTipo}:${tx.origemId}`;
}

/* Analista: saldo acumulado estimado entre duas datas (saldo inicial das contas + receitas − despesas lançadas, inclusive pendentes e futuras). */
const SaldoAcumuladoEstimadoCard = React.memo(function SaldoAcumuladoEstimadoCard({ t, db }) {
  const hoje = new Date();
  const [dataIni, setDataIni] = useState(primeiroDiaMesAtualISO());
  const [dataFim, setDataFim] = useState(`${hoje.getMonth() > 5 ? hoje.getFullYear() + 1 : hoje.getFullYear()}-06-30`);
  const [estimar, setEstimar] = useState(true);
  const mesIso = (d) => d.slice(0, 7);
  const ultimoDia = (ym) => { const [a, m] = ym.split("-").map(Number); return `${ym}-${String(new Date(a, m, 0).getDate()).padStart(2, "0")}`; };
  const valido = dataIni && dataFim && dataIni <= dataFim;

  // Lançamentos que entram: sem canceladas e sem o débito do pagamento de fatura (o gasto já está nas despesas do cartão).
  // O estorno informado ao pagar a fatura volta como crédito na data do pagamento.
  const fluxos = [];
  (db.transacoes || []).forEach((tx) => {
    if (tx.status === "cancelado" || !tx.data) return;
    const v = Number(tx.valor) || 0;
    if (tx.origemTipo === "conta" && tx.grupoPagamentoFatura) { if (Number(tx.estornoValor) > 0) fluxos.push({ data: tx.data, valor: Number(tx.estornoValor), estorno: true }); return; }
    fluxos.push({ data: tx.data, valor: tx.tipo === "Receita" ? v : -v });
  });
  const saldoInicialContas = (db.contas || []).filter((c) => c.status === "ativo").reduce((s, c) => s + (Number(c.saldoAtual) || 0), 0);

  // Média dos 3 meses anteriores ao atual, para preencher meses futuros sem nenhum lançamento daquele tipo
  const porMes = (tipo) => { const m = {}; (db.transacoes || []).forEach((tx) => { if (tx.status === "cancelado" || !tx.data || tx.tipo !== tipo || (tx.origemTipo === "conta" && tx.grupoPagamentoFatura)) return; m[mesIso(tx.data)] = (m[mesIso(tx.data)] || 0) + (Number(tx.valor) || 0); }); return m; };
  const recM = porMes("Receita"), desM = porMes("Despesa");
  const prev3 = [1, 2, 3].map((i) => { const d = new Date(hoje.getFullYear(), hoje.getMonth() - i, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`; });
  const media = (m) => { const vs = prev3.map((k) => m[k] || 0).filter((v) => v > 0); return vs.length ? vs.reduce((s, v) => s + v, 0) / vs.length : 0; };
  const mediaRec = media(recM), mediaDes = media(desM);
  const mesAtualKey = `${hoje.getFullYear()}-${String(hoje.getMonth() + 1).padStart(2, "0")}`;

  let dados = null;
  if (valido) {
    const abertura = saldoInicialContas + fluxos.filter((f) => f.data < dataIni).reduce((s, f) => s + f.valor, 0);
    const noPer = fluxos.filter((f) => f.data >= dataIni && f.data <= dataFim);
    // meses do período
    const meses = [];
    for (let [a, m] = dataIni.slice(0, 7).split("-").map(Number); `${a}-${String(m).padStart(2, "0")}` <= mesIso(dataFim); m === 12 ? (a++, m = 1) : m++) meses.push(`${a}-${String(m).padStart(2, "0")}`);
    const linhas = meses.map((ym) => {
      const f = noPer.filter((x) => mesIso(x.data) === ym);
      const rec = f.filter((x) => x.valor > 0 && !x.estorno).reduce((s, x) => s + x.valor, 0);
      const des = -f.filter((x) => x.valor < 0 || x.estorno).reduce((s, x) => s + x.valor, 0); // o estorno de fatura reduz a despesa
      const saldoMes = f.reduce((s, x) => s + x.valor, 0);
      let estimadoRec = 0, estimadoDes = 0;
      const mesCompleto = ultimoDia(ym) <= dataFim && `${ym}-01` >= dataIni;
      if (estimar && ym > mesAtualKey && mesCompleto) {
        if (!recM[ym] && mediaRec > 0) estimadoRec = mediaRec;
        if (!desM[ym] && mediaDes > 0) estimadoDes = mediaDes;
      }
      return { ym, rec, des, estimadoRec, estimadoDes, saldoMes: saldoMes + estimadoRec - estimadoDes, estimado: estimadoRec > 0 || estimadoDes > 0 };
    });
    // série diária: abertura + cada dia com movimento (+ estimativa no último dia do mês)
    const passos = new Map();
    const soma = (d, v) => passos.set(d, (passos.get(d) || 0) + v);
    noPer.forEach((f) => soma(f.data, f.valor));
    linhas.forEach((l) => { if (l.estimado) soma(ultimoDia(l.ym), l.estimadoRec - l.estimadoDes); });
    const dias = Array.from(passos.keys()).sort();
    let acc = abertura;
    const serie = [{ d: dataIni, data: dataBR(dataIni), saldo: Math.round(abertura * 100) / 100 }];
    dias.forEach((d) => { acc += passos.get(d); serie.push({ d, data: dataBR(d), saldo: Math.round(acc * 100) / 100 }); });
    if (serie[serie.length - 1].d !== dataFim) serie.push({ d: dataFim, data: dataBR(dataFim), saldo: Math.round(acc * 100) / 100 });
    let acumMes = abertura;
    linhas.forEach((l) => { acumMes += l.saldoMes; l.acumulado = acumMes; });
    const menor = serie.reduce((mn, p) => (p.saldo < mn.saldo ? p : mn), serie[0]);
    const serieMes = linhas.map((l) => ({ ym: l.ym, mes: `${MESES[Number(l.ym.slice(5, 7)) - 1]}/${l.ym.slice(2, 4)}`, saldo: Math.round(l.acumulado * 100) / 100 }));
    const recTot = linhas.reduce((s, l) => s + l.rec + l.estimadoRec, 0), desTot = linhas.reduce((s, l) => s + l.des + l.estimadoDes, 0);
    dados = { abertura, final: acc, serie, serieMes, linhas, menor, recTot, desTot, algumEstimado: linhas.some((l) => l.estimado) };
  }
  const inpSt = { ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 7px", fontSize: 12, width: "auto", minWidth: 130, flexShrink: 0 };
  const corSaldo = (v) => (v < 0 ? t.danger : t.primary);
  return (
    <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 18 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 4 }}>
        <SectionTitle t={t} title="Saldo acumulado estimado" icon={TrendingUp} />
        <div style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }}>
          <span style={{ fontSize: 11.5, color: t.textMuted, fontWeight: 600 }}>De</span>
          <InputData value={dataIni} onCommit={setDataIni} style={inpSt} aria-label="Data inicial do saldo acumulado" />
          <span style={{ fontSize: 11.5, color: t.textMuted, fontWeight: 600 }}>até</span>
          <InputData value={dataFim} onCommit={setDataFim} style={inpSt} aria-label="Data final do saldo acumulado" />
        </div>
      </div>
      <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 10 }}>Saldo inicial das contas + receitas − despesas lançadas (inclusive pendentes e futuras). Sem canceladas e sem o débito do pagamento de fatura.</div>
      {!valido ? (
        <div style={{ fontSize: 12.5, color: t.danger, padding: "12px 0" }}>A data inicial precisa ser anterior ou igual à final.</div>
      ) : (
        <>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(170px, 1fr))", gap: 10, marginBottom: 12 }}>
            <div style={{ border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 12px" }}>
              <div style={{ fontSize: 11.5, color: t.textMuted }}>Saldo em {dataBR(dataIni)}</div>
              <div className="mono" style={{ fontSize: 17, fontWeight: 700, color: corSaldo(dados.abertura) }}>{fmtBRL(dados.abertura)}</div>
            </div>
            <div style={{ border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 12px" }}>
              <div style={{ fontSize: 11.5, color: t.textMuted }}>Receitas no período</div>
              <div className="mono" style={{ fontSize: 17, fontWeight: 700, color: t.primary }}>{fmtBRL(dados.recTot)}</div>
            </div>
            <div style={{ border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 12px" }}>
              <div style={{ fontSize: 11.5, color: t.textMuted }}>Despesas no período</div>
              <div className="mono" style={{ fontSize: 17, fontWeight: 700, color: t.danger }}>{fmtBRL(dados.desTot)}</div>
            </div>
            <div style={{ border: `1px solid ${t.border}`, borderLeft: `4px solid ${corSaldo(dados.final)}`, borderRadius: 12, padding: "10px 12px" }}>
              <div style={{ fontSize: 11.5, color: t.textMuted }}>Saldo estimado em {dataBR(dataFim)}</div>
              <div className="mono" style={{ fontSize: 17, fontWeight: 700, color: corSaldo(dados.final) }}>{fmtBRL(dados.final)}</div>
            </div>
            <div style={{ border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 12px" }}>
              <div style={{ fontSize: 11.5, color: t.textMuted }}>Menor saldo no período</div>
              <div className="mono" style={{ fontSize: 17, fontWeight: 700, color: corSaldo(dados.menor.saldo) }}>{fmtBRL(dados.menor.saldo)}</div>
              <div style={{ fontSize: 11, color: t.textMuted }}>em {dados.menor.data}</div>
            </div>
          </div>
          <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12, marginBottom: 8, cursor: "pointer" }}>
            <input type="checkbox" checked={estimar} onChange={(e) => setEstimar(e.target.checked)} />
            Estimar meses futuros sem lançamento pela média dos 3 últimos meses (receitas {fmtBRL(mediaRec)} · despesas {fmtBRL(mediaDes)})
          </label>
          <ResponsiveContainer width="100%" height={260}>
            <AreaChart data={dados.serieMes} margin={{ left: 4, right: 16, top: 8, bottom: 4 }}>
              <defs>
                <linearGradient id="gradSaldoEstimado" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="0%" stopColor={t.primary} stopOpacity={0.28} />
                  <stop offset="100%" stopColor={t.primary} stopOpacity={0.02} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" stroke={t.border} />
              <XAxis dataKey="mes" tick={{ fontSize: 10.5, fill: t.textMuted }} minTickGap={12} />
              <YAxis tick={{ fontSize: 11, fill: t.textMuted }} tickFormatter={(v) => (Math.abs(v) >= 1000 ? `${(v / 1000).toFixed(Math.abs(v) % 1000 ? 1 : 0)}k` : String(v))} width={48} />
              <Tooltip formatter={(v) => [fmtBRL(v), "Saldo no fim do mês"]} contentStyle={tooltipBox(t)} />
              <ReferenceLine y={0} stroke={t.danger} strokeDasharray="4 3" />
              <Area type="monotone" dataKey="saldo" name="Saldo acumulado" stroke={t.primary} fill="url(#gradSaldoEstimado)" strokeWidth={2} dot={{ r: 3, fill: t.primary }} activeDot={{ r: 5 }} isAnimationActive={false} />
            </AreaChart>
          </ResponsiveContainer>
          {dados.linhas.length > 0 && dados.linhas.length <= 24 && (
            <div style={{ overflowX: "auto", marginTop: 10 }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead>
                  <tr style={{ color: t.textMuted, textAlign: "right" }}>
                    <th style={{ textAlign: "left", padding: "6px 8px", fontWeight: 600 }}>Mês</th>
                    <th style={{ padding: "6px 8px", fontWeight: 600 }}>Receitas</th>
                    <th style={{ padding: "6px 8px", fontWeight: 600 }}>Despesas</th>
                    <th style={{ padding: "6px 8px", fontWeight: 600 }}>Saldo do mês</th>
                    <th style={{ padding: "6px 8px", fontWeight: 600 }}>Acumulado no fim do mês</th>
                  </tr>
                </thead>
                <tbody>
                  {dados.linhas.map((l) => (
                    <tr key={l.ym} style={{ borderTop: `1px solid ${t.border}`, textAlign: "right" }}>
                      <td style={{ textAlign: "left", padding: "6px 8px" }}>{MESES_LONGOS[Number(l.ym.slice(5, 7)) - 1]}/{l.ym.slice(2, 4)}{l.estimado ? " *" : ""}</td>
                      <td className="mono" style={{ padding: "6px 8px" }}>{fmtBRL(l.rec + l.estimadoRec)}</td>
                      <td className="mono" style={{ padding: "6px 8px" }}>{fmtBRL(l.des + l.estimadoDes)}</td>
                      <td className="mono" style={{ padding: "6px 8px", color: corSaldo(l.saldoMes) }}>{fmtBRL(l.saldoMes)}</td>
                      <td className="mono" style={{ padding: "6px 8px", fontWeight: 700, color: corSaldo(l.acumulado) }}>{fmtBRL(l.acumulado)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {dados.algumEstimado && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 4 }}>* Mês sem lançamentos completado pela média dos 3 últimos meses.</div>}
            </div>
          )}
        </>
      )}
    </div>
  );
});

/* Analista: quanto das despesas do mês são compras parceladas x únicas (e fixas/metas à parte) e quanto em parcelas termina no mês. */
const classeDespesaMes = (tx) => (tx.metaId ? "metas" : tx.fixa ? "fixas" : (Number(tx.parcelaTotal) || 0) > 1 ? "parceladas" : "unicas");
const ComprasParceladasCard = React.memo(function ComprasParceladasCard({ t, db }) {
  const hoje = new Date();
  const [ano, setAno] = useState(hoje.getFullYear());
  const [mes, setMes] = useState(hoje.getMonth());
  const despesasDoMes = (a, m) => {
    const pref = `${a}-${String(m + 1).padStart(2, "0")}`;
    return (db.transacoes || []).filter((x) => x.tipo === "Despesa" && x.status !== "cancelado" && !(x.origemTipo === "conta" && x.grupoPagamentoFatura) && (x.data || "").startsWith(pref));
  };
  const lista = despesasDoMes(ano, mes);
  const soma = (arr) => arr.reduce((s, x) => s + (Number(x.valor) || 0), 0);
  const grupos = [
    { id: "unicas", nome: "Compras únicas", cor: t.primary },
    { id: "parceladas", nome: "Compras parceladas", cor: t.accent },
    { id: "fixas", nome: "Fixas / recorrentes", cor: "#7c5cc4" },
    { id: "metas", nome: "Aportes de metas", cor: "#6b7280" }
  ].map((g) => { const itens = lista.filter((x) => classeDespesaMes(x) === g.id); return { ...g, itens, total: soma(itens), qtd: itens.length }; });
  const total = grupos.reduce((s, g) => s + g.total, 0);
  const parc = grupos.find((g) => g.id === "parceladas");
  const unic = grupos.find((g) => g.id === "unicas");
  const terminam = parc.itens.filter((x) => (Number(x.parcelaAtual) || 0) === (Number(x.parcelaTotal) || 0)).sort((a, b) => (Number(b.valor) || 0) - (Number(a.valor) || 0));
  const totalTerminam = soma(terminam);
  const proxMes = mes === 11 ? 0 : mes + 1, proxAno = mes === 11 ? ano + 1 : ano;
  const parcProx = soma(despesasDoMes(proxAno, proxMes).filter((x) => classeDespesaMes(x) === "parceladas"));
  const pct = (v) => (total > 0 ? Math.round((v / total) * 100) : 0);
  const limpaNome = (d) => String(d || "").replace(/\s*\(\d+\/\d+\)\s*$/, "");
  const anos = Array.from(new Set([hoje.getFullYear() - 1, hoje.getFullYear(), hoje.getFullYear() + 1, ...(db.transacoes || []).map((x) => Number((x.data || "").slice(0, 4))).filter(Boolean)])).sort((a, b) => a - b);
  const selSt = { ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12.5, flex: "none", width: "auto" };
  const dadosPie = grupos.filter((g) => g.total > 0).map((g) => ({ name: g.nome, value: Math.round(g.total * 100) / 100, fill: g.cor }));
  return (
    <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 18 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 4 }}>
        <SectionTitle t={t} title="Compras parceladas x únicas no mês" icon={CreditCard} />
        <div style={{ display: "flex", gap: 6 }}>
          <select aria-label="Mês das compras" value={mes} onChange={(e) => setMes(Number(e.target.value))} style={selSt}>
            {MESES_LONGOS.map((m, i) => <option key={m} value={i}>{m}</option>)}
          </select>
          <select aria-label="Ano das compras" value={ano} onChange={(e) => setAno(Number(e.target.value))} style={selSt}>
            {anos.map((a) => <option key={a} value={a}>{a}</option>)}
          </select>
        </div>
      </div>
      <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 12 }}>Despesas de {MESES_LONGOS[mes]} de {ano} (sem canceladas e sem o débito do pagamento de fatura), separadas por tipo de compra.</div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(170px, 1fr))", gap: 10, marginBottom: 14 }}>
        <div style={{ border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 12px" }}>
          <div style={{ fontSize: 11.5, color: t.textMuted }}>Total de despesas do mês</div>
          <div className="mono" style={{ fontSize: 18, fontWeight: 700 }}>{fmtBRL(total)}</div>
          <div style={{ fontSize: 11, color: t.textMuted }}>{lista.length} lançamento(s)</div>
        </div>
        {[unic, parc].map((g) => (
          <div key={g.id} style={{ border: `1px solid ${t.border}`, borderLeft: `4px solid ${g.cor}`, borderRadius: 12, padding: "10px 12px" }}>
            <div style={{ fontSize: 11.5, color: t.textMuted }}>{g.nome}</div>
            <div className="mono" style={{ fontSize: 18, fontWeight: 700, color: g.cor }}>{fmtBRL(g.total)}</div>
            <div style={{ fontSize: 11, color: t.textMuted }}>{pct(g.total)}% das despesas · {g.qtd} lançamento(s)</div>
          </div>
        ))}
        <div style={{ border: `1px solid ${t.border}`, borderLeft: `4px solid ${t.danger}`, borderRadius: 12, padding: "10px 12px" }}>
          <div style={{ fontSize: 11.5, color: t.textMuted }}>Parcelas que acabam em {MESES_LONGOS[mes]}</div>
          <div className="mono" style={{ fontSize: 18, fontWeight: 700, color: t.danger }}>{fmtBRL(totalTerminam)}</div>
          <div style={{ fontSize: 11, color: t.textMuted }}>{terminam.length} parcela(s) final(is)</div>
        </div>
      </div>
      {total === 0 ? (
        <div style={{ fontSize: 12.5, color: t.textMuted, padding: "14px 0" }}>Nenhuma despesa lançada nesse mês.</div>
      ) : (
        <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14 }}>
          <div>
            <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 4 }}>Como as despesas do mês se dividem</div>
            <ResponsiveContainer width="100%" height={220}>
              <PieChart>
                <Pie data={dadosPie} dataKey="value" nameKey="name" innerRadius={55} outerRadius={85} paddingAngle={2} isAnimationActive={false}>
                  {dadosPie.map((d) => <Cell key={d.name} fill={d.fill} />)}
                </Pie>
                <Tooltip formatter={(v, n) => [fmtBRL(v), n]} contentStyle={tooltipBox(t)} />
                <Legend wrapperStyle={{ fontSize: 11.5 }} />
              </PieChart>
            </ResponsiveContainer>
            {(grupos[2].total > 0 || grupos[3].total > 0) && (
              <div style={{ fontSize: 11, color: t.textMuted }}>Fora de únicas e parceladas: fixas/recorrentes {fmtBRL(grupos[2].total)} e aportes de metas {fmtBRL(grupos[3].total)}.</div>
            )}
          </div>
          <div>
            <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 6 }}>Parcelas que terminam em {MESES_LONGOS[mes]}</div>
            {terminam.length === 0 ? (
              <div style={{ fontSize: 12, color: t.textMuted }}>Nenhuma compra parcelada tem a última parcela neste mês.</div>
            ) : (
              <div>
                {terminam.slice(0, 8).map((x) => (
                  <div key={x.id} style={{ display: "flex", justifyContent: "space-between", gap: 8, fontSize: 12.5, padding: "6px 0", borderBottom: `1px solid ${t.border}` }}>
                    <span style={{ minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{limpaNome(x.descricao)} <span style={{ color: t.textMuted }}>({x.parcelaAtual}/{x.parcelaTotal})</span></span>
                    <span className="mono" style={{ fontWeight: 600 }}>{fmtBRL(x.valor)}</span>
                  </div>
                ))}
                {terminam.length > 8 && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 4 }}>+ {terminam.length - 8} outra(s) parcela(s) final(is) — total acima.</div>}
              </div>
            )}
            <div style={{ fontSize: 12, marginTop: 10, lineHeight: 1.5 }}>
              Parceladas em {MESES_LONGOS[proxMes]}: <strong className="mono">{fmtBRL(parcProx)}</strong>
              <span style={{ color: t.textMuted }}> (neste mês: {fmtBRL(parc.total)}{parc.total > 0 ? ` · ${parcProx <= parc.total ? "queda" : "alta"} de ${fmtBRL(Math.abs(parc.total - parcProx))}` : ""})</span>
            </div>
          </div>
        </div>
      )}
    </div>
  );
});

const AnalistaFinanceiroView = React.memo(function AnalistaFinanceiroView({ t, db, onVerTransacoes, onVerRelatorios }) {
  const [dataIni, setDataIni] = useState(primeiroDiaMesAtualISO());
  const [dataFim, setDataFim] = useState(ultimoDiaMesAtualISO());
  // Mantém o período sempre válido: se o "de" avançar para depois do "até" (ex.: trocou o mês do início
  // e o fim ficou para trás), empurra o "até" para o fim do mês do "de" — e vice-versa — em vez de deixar
  // o intervalo invertido/vazio silenciosamente.
  const [filtroTipo, setFiltroTipo] = useState(""); // "" | Receita | Despesa
  const [filtroOrigem, setFiltroOrigem] = useState(""); // "" | "conta:id" | "cartao:id"
  const [filtroCategoria, setFiltroCategoria] = useState("");
  const [filtroStatus, setFiltroStatus] = useState(""); // "" | pendente | concluido
  const [busca, setBusca] = useState("");
  const [verTodasPagas, setVerTodasPagas] = useState(false);
  const [verTodasPendentes, setVerTodasPendentes] = useState(false);

  const contasAtivas = ordenarPorNome((db.contas || []).filter((c) => c.status === "ativo"), "nomeConta");
  const cartoesAtivos = ordenarPorNome((db.cartoes || []).filter((c) => c.status === "ativo"));
  const categoriasOrdenadas = ordenarPorNome(db.categorias || []);

  // Mesma base do módulo Relatórios: ignora canceladas e o débito interno de pagamento de fatura
  // (que já representa, num único lançamento, o total das despesas do cartão quitadas).
  const base = (db.transacoes || [])
    .filter((tx) => tx.status !== "cancelado")
    .filter((tx) => !(tx.origemTipo === "conta" && tx.grupoPagamentoFatura))
    .filter((tx) => !dataIni || (tx.data && tx.data >= dataIni))
    .filter((tx) => !dataFim || (tx.data && tx.data <= dataFim));

  const filtradas = base
    .filter((tx) => !filtroTipo || tx.tipo === filtroTipo)
    .filter((tx) => !filtroOrigem || origemChave(tx) === filtroOrigem)
    .filter((tx) => !filtroCategoria || tx.categoriaId === filtroCategoria)
    .filter((tx) => !filtroStatus || tx.status === filtroStatus)
    .filter((tx) => !busca.trim() || (tx.descricao || "").toLowerCase().includes(busca.trim().toLowerCase()));

  const totalReceitas = filtradas.filter((tx) => tx.tipo === "Receita").reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const totalDespesas = filtradas.filter((tx) => tx.tipo === "Despesa").reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
  const saldoPeriodo = totalReceitas - totalDespesas;
  const totalPendente = filtradas.filter((tx) => tx.status === "pendente").reduce((s, tx) => s + (Number(tx.valor) || 0), 0);

  const resumo = [
    { label: "Receitas no período", valor: totalReceitas, icon: TrendingUp, tone: t.primary },
    { label: "Despesas no período", valor: totalDespesas, icon: TrendingDown, tone: t.danger },
    { label: "Saldo do período", valor: saldoPeriodo, icon: Wallet, tone: saldoPeriodo >= 0 ? t.primary : t.danger },
    { label: "Pendente (a pagar/receber)", valor: totalPendente, icon: CalendarClock, tone: t.accent }
  ];

  const saldoAcumuladoDia = (() => {
    const porDia = new Map();
    filtradas.forEach((tx) => {
      if (!tx.data) return;
      const delta = tx.tipo === "Receita" ? (Number(tx.valor) || 0) : -(Number(tx.valor) || 0);
      porDia.set(tx.data, (porDia.get(tx.data) || 0) + delta);
    });
    const dias = Array.from(porDia.keys()).sort();
    let acumulado = 0;
    return dias.map((d) => { acumulado += porDia.get(d); return { data: dataBR(d), saldo: acumulado }; });
  })();

  const fluxoPorDia = (() => {
    const mapa = new Map();
    filtradas.forEach((tx) => {
      if (!tx.data) return;
      if (!mapa.has(tx.data)) mapa.set(tx.data, { data: tx.data, Receita: 0, Despesa: 0 });
      mapa.get(tx.data)[tx.tipo] += Number(tx.valor) || 0;
    });
    return Array.from(mapa.values()).sort((a, b) => a.data.localeCompare(b.data)).map((d) => ({ ...d, data: dataBR(d.data) }));
  })();

  // Cada categoria já tem sua própria cor cadastrada (usada em todo o app) — reaproveitada aqui.
  const despesasPorCategoria = (() => {
    const mapa = new Map();
    filtradas.filter((tx) => tx.tipo === "Despesa").forEach((tx) => {
      const cat = tx.categoriaId ? db.categorias.find((c) => c.id === tx.categoriaId) : null;
      const chave = cat ? cat.id : "sem-categoria";
      if (!mapa.has(chave)) mapa.set(chave, { categoriaId: cat ? cat.id : null, categoria: cat ? cat.nome : "Sem categoria", cor: cat ? cat.cor : t.textMuted, total: 0 });
      mapa.get(chave).total += Number(tx.valor) || 0;
    });
    // % que cada categoria representa da receita do período, e comparação com a meta ideal de alocação
    // (50% Fixo / 30% Variável / 10% Lazer / 10% Investimentos) — só preenchida pra categorias com esse nome.
    return Array.from(mapa.values())
      .map((d) => {
        // Meta % da aba Planejamento (mês de início do período); sem % definido, padrão 50/30/10/10
        const [anoIni, mesIni] = (dataIni || hojeISO()).split("-").map(Number);
        const metaDef = d.categoriaId ? metaEfetivaCategoria(db, d.categoriaId, anoIni, mesIni - 1, totalReceitas) : null;
        const idealPct = metaDef && metaDef.origem !== "valor" ? metaDef.pct : null;
        const pctReceita = totalReceitas > 0 ? (d.total / totalReceitas) * 100 : null;
        return {
          ...d,
          pctReceita,
          idealPct,
          idealValor: idealPct != null && totalReceitas > 0 ? (idealPct / 100) * totalReceitas : null,
          pctLabel: pctReceita != null ? `${pctReceita.toFixed(0)}%${idealPct != null ? ` (ideal ${idealPct}%)` : ""}` : ""
        };
      })
      .sort((a, b) => b.total - a.total);
  })();

  const despesasPorSubcategoria = (() => {
    const mapa = new Map();
    filtradas.filter((tx) => tx.tipo === "Despesa").forEach((tx) => {
      const nome = subcategoriaNome(db, tx) || "Sem subcategoria";
      mapa.set(nome, (mapa.get(nome) || 0) + (Number(tx.valor) || 0));
    });
    return Array.from(mapa.entries()).map(([subcategoria, total]) => ({ subcategoria, total })).sort((a, b) => b.total - a.total).slice(0, 10);
  })();

  const porOrigem = (() => {
    const mapa = new Map();
    filtradas.forEach((tx) => {
      const chave = origemChave(tx);
      if (!mapa.has(chave)) mapa.set(chave, { origem: origemNome(db, tx), Receita: 0, Despesa: 0 });
      mapa.get(chave)[tx.tipo] += Number(tx.valor) || 0;
    });
    return Array.from(mapa.values()).sort((a, b) => (b.Receita + b.Despesa) - (a.Receita + a.Despesa));
  })();

  const statusDespesas = { concluido: 0, pendente: 0 };
  const statusReceitas = { concluido: 0, pendente: 0 };
  filtradas.forEach((tx) => {
    const alvo = tx.tipo === "Despesa" ? statusDespesas : statusReceitas;
    if (tx.status === "concluido") alvo.concluido += Number(tx.valor) || 0;
    else if (tx.status === "pendente") alvo.pendente += Number(tx.valor) || 0;
  });

  const top10Despesas = filtradas.filter((tx) => tx.tipo === "Despesa").slice().sort((a, b) => (Number(b.valor) || 0) - (Number(a.valor) || 0)).slice(0, 10);

  const despesasPagas = filtradas.filter((tx) => tx.tipo === "Despesa" && tx.status === "concluido").slice().sort((a, b) => (b.data || "").localeCompare(a.data || ""));
  const despesasPendentes = filtradas.filter((tx) => tx.tipo === "Despesa" && tx.status === "pendente").slice().sort((a, b) => (a.data || "").localeCompare(b.data || ""));

  const limparFiltros = () => {
    setDataIni(primeiroDiaMesAtualISO()); setDataFim(ultimoDiaMesAtualISO());
    setFiltroTipo(""); setFiltroOrigem(""); setFiltroCategoria(""); setFiltroStatus(""); setBusca("");
  };
  const filtrosAtivos = filtroTipo || filtroOrigem || filtroCategoria || filtroStatus || busca.trim();
  const selectFiltro = { ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 7, padding: "5px 8px", fontSize: 12.5, width: "auto" };

  return (
    <div>
      <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 16 }}>
        <div>
          <SectionTitle t={t} title="Análise Avançada" icon={LineChartIcon} />
          <p style={{ fontSize: 12, color: t.textMuted, margin: "-8px 0 0", maxWidth: 560 }}>
            Mesmos lançamentos de "Transações", sob outra lente: tendências, categorias e contas/cartões lado a lado. Os filtros abaixo só recortam esta tela.
          </p>
        </div>
        <div style={{ display: "flex", gap: 8 }}>
          <button onClick={onVerTransacoes} style={btnGhost(t)}><Receipt size={14} /> Ver transações</button>
          <button onClick={onVerRelatorios} style={btnGhost(t)}><FileText size={14} /> Exportar relatório</button>
        </div>
      </div>

      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 18, flexWrap: "wrap", background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, padding: "8px 12px" }}>
        <span style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, color: t.textMuted, fontWeight: 600 }}><Calendar size={13} /> Período:</span>
        <InputData value={dataIni} onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIni || "").slice(0, 7)) setDataFim(fimDoMesISO(v)); setDataIni(v); }} onBlurAjuste={() => { if (dataIni && dataFim && dataIni > dataFim) setDataFim(fimDoMesISO(dataIni)); }} style={{ ...selectFiltro, minWidth: 130, flexShrink: 0 }} />
        <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
        <InputData value={dataFim} onCommit={setDataFim} onBlurAjuste={() => { if (dataIni && dataFim && dataFim < dataIni) setDataIni(inicioDoMesISO(dataFim)); }} style={{ ...selectFiltro, minWidth: 130, flexShrink: 0 }} />

        <span style={{ width: 1, alignSelf: "stretch", background: t.border, margin: "0 2px" }} />

        <select value={filtroTipo} onChange={(e) => setFiltroTipo(e.target.value)} style={selectFiltro}>
          <option value="">Receitas e Despesas</option>
          <option value="Receita">Só Receitas</option>
          <option value="Despesa">Só Despesas</option>
        </select>

        <select value={filtroOrigem} onChange={(e) => setFiltroOrigem(e.target.value)} style={selectFiltro}>
          <option value="">Todas as contas/cartões</option>
          {contasAtivas.length > 0 && (
            <optgroup label="Contas">
              {contasAtivas.map((c) => <option key={c.id} value={`conta:${c.id}`}>{c.nomeConta}</option>)}
            </optgroup>
          )}
          {cartoesAtivos.length > 0 && (
            <optgroup label="Cartões">
              {cartoesAtivos.map((c) => <option key={c.id} value={`cartao:${c.id}`}>{c.nome}</option>)}
            </optgroup>
          )}
        </select>

        <select value={filtroCategoria} onChange={(e) => setFiltroCategoria(e.target.value)} style={selectFiltro}>
          <option value="">Todas as categorias</option>
          {categoriasOrdenadas.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
        </select>

        <select value={filtroStatus} onChange={(e) => setFiltroStatus(e.target.value)} style={selectFiltro}>
          <option value="">Todos os status</option>
          <option value="concluido">Pago/Recebido</option>
          <option value="pendente">Pendente</option>
        </select>

        <input value={busca} onChange={(e) => setBusca(e.target.value)} placeholder="Buscar descrição…" style={{ ...selectFiltro, width: 170 }} />

        {filtrosAtivos && (
          <button onClick={limparFiltros} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600 }}>
            <X size={12} /> limpar filtros
          </button>
        )}
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 12, marginBottom: 18 }}>
        {resumo.map((r) => (
          <div key={r.label} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "14px 16px", boxShadow: t.shadow }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
              <span style={{ fontSize: 12, color: t.textMuted, fontWeight: 600 }}>{r.label}</span>
              <div style={{ width: 26, height: 26, borderRadius: 7, background: `${r.tone}18`, display: "flex", alignItems: "center", justifyContent: "center" }}>
                <r.icon size={13} color={r.tone} />
              </div>
            </div>
            <div className="mono" style={{ fontSize: 18, fontWeight: 600 }}>{fmtBRL(r.valor)}</div>
          </div>
        ))}
      </div>

      <SaldoAcumuladoEstimadoCard t={t} db={db} />

      <ComprasParceladasCard t={t} db={db} />

      {filtradas.length === 0 ? (
        <EmptyState t={t} text="Nenhum lançamento encontrado para esse período/filtros. Ajuste os filtros acima ou cadastre transações em “Transações”." />
      ) : (
        <>
          <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
            <ChartCard t={t} title="Saldo acumulado no período" subtitle="Receitas − despesas, dia a dia">
              {saldoAcumuladoDia.length === 0 ? <EmptyChart t={t} /> : (
                <ResponsiveContainer width="100%" height={230}>
                  <AreaChart data={saldoAcumuladoDia}>
                    <defs>
                      <linearGradient id="gradSaldoAnalista" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="5%" stopColor={t.primary} stopOpacity={0.35} />
                        <stop offset="95%" stopColor={t.primary} stopOpacity={0} />
                      </linearGradient>
                    </defs>
                    <CartesianGrid stroke={t.border} vertical={false} />
                    <XAxis dataKey="data" tick={{ fill: t.textMuted, fontSize: 10.5 }} axisLine={{ stroke: t.border }} tickLine={false} />
                    <YAxis tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} />
                    <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                    <Area type="monotone" dataKey="saldo" name="Saldo acumulado" stroke={t.primary} fill="url(#gradSaldoAnalista)" strokeWidth={2} isAnimationActive={false} />
                  </AreaChart>
                </ResponsiveContainer>
              )}
            </ChartCard>

            <ChartCard t={t} title="Receitas vs. Despesas por dia" subtitle="Soma dos lançamentos em cada data">
              {fluxoPorDia.length === 0 ? <EmptyChart t={t} /> : (
                <ResponsiveContainer width="100%" height={230}>
                  <BarChart data={fluxoPorDia}>
                    <CartesianGrid stroke={t.border} vertical={false} />
                    <XAxis dataKey="data" tick={{ fill: t.textMuted, fontSize: 10.5 }} axisLine={{ stroke: t.border }} tickLine={false} />
                    <YAxis tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} />
                    <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                    <Legend wrapperStyle={{ fontSize: 12, color: t.text }} />
                    <Bar dataKey="Receita" fill={t.primary} radius={[4, 4, 0, 0]} isAnimationActive={false} />
                    <Bar dataKey="Despesa" fill={t.danger} radius={[4, 4, 0, 0]} isAnimationActive={false} />
                  </BarChart>
                </ResponsiveContainer>
              )}
            </ChartCard>
          </div>

          <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
            <ChartCard t={t} title="Despesas por categoria" subtitle="Total gasto e % da receita em cada categoria, frente à meta ideal (50% Fixo / 30% Variável / 10% Lazer / 10% Investimentos)">
              {despesasPorCategoria.length === 0 ? <EmptyChart t={t} /> : (
                <ResponsiveContainer width="100%" height={Math.max(240, despesasPorCategoria.length * 44 + 50)}>
                  <BarChart data={despesasPorCategoria} layout="vertical" margin={{ left: 8, right: 96, top: 4, bottom: 4 }} barGap={2}>
                    <CartesianGrid stroke={t.border} horizontal={false} />
                    <XAxis type="number" tick={{ fill: t.textMuted, fontSize: 10.5 }} axisLine={{ stroke: t.border }} tickLine={false} />
                    <YAxis type="category" dataKey="categoria" tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} width={110} />
                    <Tooltip
                      contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }}
                      itemStyle={{ color: t.text }} labelStyle={{ color: t.text }}
                      formatter={(value, name, props) => {
                        if (name === "Ideal") return [`${fmtBRL(value)} (${props.payload.idealPct}% da receita)`, name];
                        const pct = props.payload.pctReceita;
                        return [`${fmtBRL(value)}${pct != null ? ` (${pct.toFixed(0)}% da receita)` : ""}`, name];
                      }}
                    />
                    <Legend wrapperStyle={{ fontSize: 12, color: t.text }} />
                    <Bar dataKey="total" name="Despesas" radius={[0, 4, 4, 0]} isAnimationActive={false}>
                      {despesasPorCategoria.map((d, i) => <Cell key={i} fill={d.cor} />)}
                      <LabelList dataKey="pctLabel" position="right" style={{ fill: t.textMuted, fontSize: 10.5 }} />
                    </Bar>
                    <Bar dataKey="idealValor" name="Ideal" fill={t.textMuted} fillOpacity={0.28} radius={[0, 4, 4, 0]} isAnimationActive={false} />
                  </BarChart>
                </ResponsiveContainer>
              )}
            </ChartCard>

            <ChartCard t={t} title="Despesas por subcategoria" subtitle="Top 10 subcategorias com maior gasto">
              {despesasPorSubcategoria.length === 0 ? <EmptyChart t={t} /> : (
                <ResponsiveContainer width="100%" height={Math.max(220, despesasPorSubcategoria.length * 32 + 40)}>
                  <BarChart data={despesasPorSubcategoria} layout="vertical" margin={{ left: 8 }}>
                    <CartesianGrid stroke={t.border} horizontal={false} />
                    <XAxis type="number" tick={{ fill: t.textMuted, fontSize: 10.5 }} axisLine={{ stroke: t.border }} tickLine={false} />
                    <YAxis type="category" dataKey="subcategoria" tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} width={110} />
                    <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                    <Bar dataKey="total" name="Despesas" fill={t.danger} radius={[0, 4, 4, 0]} isAnimationActive={false} />
                  </BarChart>
                </ResponsiveContainer>
              )}
            </ChartCard>
          </div>

          <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.2fr 1fr", gap: 14, marginBottom: 14 }}>
            <ChartCard t={t} title="Receitas x Despesas por conta/cartão" subtitle="Movimentação total em cada origem financeira">
              {porOrigem.length === 0 ? <EmptyChart t={t} /> : (
                <ResponsiveContainer width="100%" height={Math.max(220, porOrigem.length * 40 + 50)}>
                  <BarChart data={porOrigem} layout="vertical" margin={{ left: 8 }}>
                    <CartesianGrid stroke={t.border} horizontal={false} />
                    <XAxis type="number" tick={{ fill: t.textMuted, fontSize: 10.5 }} axisLine={{ stroke: t.border }} tickLine={false} />
                    <YAxis type="category" dataKey="origem" tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} width={120} />
                    <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                    <Legend wrapperStyle={{ fontSize: 12, color: t.text }} />
                    <Bar dataKey="Receita" fill={t.primary} radius={[0, 4, 4, 0]} isAnimationActive={false} />
                    <Bar dataKey="Despesa" fill={t.danger} radius={[0, 4, 4, 0]} isAnimationActive={false} />
                  </BarChart>
                </ResponsiveContainer>
              )}
            </ChartCard>

            <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
              <SectionTitle t={t} title="Status dos lançamentos" icon={CheckCircle2} />
              {[
                { label: "Despesas", dados: statusDespesas },
                { label: "Receitas", dados: statusReceitas }
              ].map(({ label, dados }) => {
                const total = dados.concluido + dados.pendente;
                const pctConcluido = total > 0 ? (dados.concluido / total) * 100 : 0;
                const pctPendente = total > 0 ? (dados.pendente / total) * 100 : 0;
                return (
                  <div key={label} style={{ marginBottom: 18 }}>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5, marginBottom: 8 }}>
                      <span style={{ fontWeight: 600 }}>{label}</span>
                      <span className="mono" style={{ color: t.textMuted }}>{fmtBRL(total)}</span>
                    </div>
                    <div style={{ height: 10, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden", display: "flex" }}>
                      <div style={{ height: "100%", width: `${pctConcluido}%`, background: t.primary }} />
                      <div style={{ height: "100%", width: `${pctPendente}%`, background: t.accent }} />
                    </div>
                    <div style={{ display: "flex", gap: 16, marginTop: 8, fontSize: 11.5, flexWrap: "wrap" }}>
                      <span style={{ display: "flex", alignItems: "center", gap: 5, color: t.textMuted }}>
                        <span style={{ width: 8, height: 8, borderRadius: "50%", background: t.primary }} />
                        {label === "Despesas" ? "Paga" : "Recebida"} <span className="mono" style={{ color: t.text, fontWeight: 600 }}>{fmtBRL(dados.concluido)}</span>
                      </span>
                      <span style={{ display: "flex", alignItems: "center", gap: 5, color: t.textMuted }}>
                        <span style={{ width: 8, height: 8, borderRadius: "50%", background: t.accent }} />
                        Pendente <span className="mono" style={{ color: t.text, fontWeight: 600 }}>{fmtBRL(dados.pendente)}</span>
                      </span>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 14 }}>
            <SectionTitle t={t} title="Despesas Pagas e Pendentes" icon={CheckCircle2} />
            {despesasPagas.length === 0 && despesasPendentes.length === 0 ? (
              <EmptyState t={t} text="Nenhuma despesa no período filtrado." />
            ) : (
              <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginTop: 4 }}>
                {[
                  { titulo: "Pagas", dados: despesasPagas, cor: t.primary, verTodas: verTodasPagas, setVerTodas: setVerTodasPagas },
                  { titulo: "Pendentes", dados: despesasPendentes, cor: t.accent, verTodas: verTodasPendentes, setVerTodas: setVerTodasPendentes }
                ].map(({ titulo, dados, cor, verTodas, setVerTodas }) => {
                  const LIMITE = 6;
                  const exibidas = verTodas ? dados : dados.slice(0, LIMITE);
                  const total = dados.reduce((s, tx) => s + (Number(tx.valor) || 0), 0);
                  return (
                    <div key={titulo}>
                      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
                        <span style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, fontWeight: 700 }}>
                          <span style={{ width: 8, height: 8, borderRadius: "50%", background: cor }} /> {titulo}
                          <span style={{ color: t.textMuted, fontWeight: 500 }}>({dados.length})</span>
                        </span>
                        <span className="mono" style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted }}>{fmtBRL(total)}</span>
                      </div>
                      {dados.length === 0 ? (
                        <p style={{ fontSize: 12, color: t.textMuted }}>Nenhuma despesa {titulo === "Pagas" ? "paga" : "pendente"} no período.</p>
                      ) : (
                        <>
                          <div style={{ overflowX: "auto" }}>
                            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                              <thead>
                                <tr>
                                  {["Data", "Descrição", "Categoria", "Valor"].map((h, i) => (
                                    <th key={h} style={{ textAlign: i === 3 ? "right" : "left", padding: "6px 8px", fontSize: 10, textTransform: "uppercase", letterSpacing: 0.3, color: t.textMuted, borderBottom: `1px solid ${t.border}` }}>{h}</th>
                                  ))}
                                </tr>
                              </thead>
                              <tbody>
                                {exibidas.map((tx) => (
                                  <tr key={tx.id}>
                                    <td style={tdStyle(t)}>{dataBR(tx.data)}</td>
                                    <td style={{ ...tdStyle(t), color: t.text, fontWeight: 500 }}>{tx.descricao}</td>
                                    <td style={tdStyle(t)}>{categoriaNome(db, tx) || "—"}</td>
                                    <td className="mono" style={{ ...tdStyle(t), textAlign: "right", fontWeight: 600, color: t.text }}>{fmtBRL(tx.valor)}</td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                          {dados.length > LIMITE && (
                            <button onClick={() => setVerTodas(!verTodas)} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600, marginTop: 10, cursor: "pointer", padding: 0 }}>
                              {verTodas ? "Exibir menos" : `Exibir mais (${dados.length - LIMITE})`}
                              <ChevronRight size={13} style={{ transform: verTodas ? "rotate(-90deg)" : "rotate(90deg)", transition: "transform .15s" }} />
                            </button>
                          )}
                        </>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 14 }}>
            <SectionTitle t={t} title="Top 10 maiores despesas" icon={TrendingDown} />
            {top10Despesas.length === 0 ? <EmptyState t={t} text="Nenhuma despesa no período filtrado." /> : (
              <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                  <thead>
                    <tr>
                      {["Data", "Descrição", "Categoria", "Origem", "Valor"].map((h, i) => (
                        <th key={h} style={{ textAlign: i === 4 ? "right" : "left", padding: "8px 10px", fontSize: 10.5, textTransform: "uppercase", letterSpacing: 0.3, color: t.textMuted, borderBottom: `1px solid ${t.border}` }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {top10Despesas.map((tx) => (
                      <tr key={tx.id}>
                        <td style={tdStyle(t)}>{dataBR(tx.data)}</td>
                        <td style={{ ...tdStyle(t), color: t.text, fontWeight: 500 }}>{tx.descricao}</td>
                        <td style={tdStyle(t)}>{categoriaNome(db, tx) || "—"}</td>
                        <td style={tdStyle(t)}>{origemNome(db, tx)}</td>
                        <td className="mono" style={{ ...tdStyle(t), textAlign: "right", fontWeight: 600, color: t.text }}>{fmtBRL(tx.valor)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </>
      )}
    </div>
  );
});

const InvestimentosView = React.memo(function InvestimentosView({ t, db, onChange }) {
  const [modal, setModal] = useState(null); // {} novo | {dado} editar ativo
  const [ativoAbertoId, setAtivoAbertoId] = useState(null);
  const [editandoIndice, setEditandoIndice] = useState(null); // "selic" | "cdi" | "ipca" | "dolar" | "bitcoin" | null
  const [rascunhoIndice, setRascunhoIndice] = useState("");
  const [editandoMeta, setEditandoMeta] = useState(false);
  const [rascunhoMeta, setRascunhoMeta] = useState(0);
  const [filtroDonutInst, setFiltroDonutInst] = useState("");
  const hoje = new Date();
  const [mesSel, setMesSel] = useState(hoje.getMonth());
  const [anoSel, setAnoSel] = useState(hoje.getFullYear());
  const [periodoEvolucao, setPeriodoEvolucao] = useState("12m"); // mesAtual | 12m | 2a | 5a | 10a
  const [filtroClassePizza, setFiltroClassePizza] = useState(""); // "" = tudo (por classe) | "Ações" etc. (por ativo dentro da classe)
  const [filtroClasseLista, setFiltroClasseLista] = useState(""); // "" = todas as classes
  const [classeExpandida, setClasseExpandida] = useState(null);
  const [editandoMetas, setEditandoMetas] = useState(false);
  const [rascunhoMetas, setRascunhoMetas] = useState({});
  const [rascunhoBrapiToken, setRascunhoBrapiToken] = useState("");
  const [atualizandoPrecos, setAtualizandoPrecos] = useState(false);
  const [erroPrecos, setErroPrecos] = useState("");
  const [mensagemPrecos, setMensagemPrecos] = useState("");
  const [aporteCentavos, setAporteCentavos] = useState(0);
  const [classeExpandidaSugestao, setClasseExpandidaSugestao] = useState(null);
  const [verTodosEmissores, setVerTodosEmissores] = useState(false);

  const ativos = db.ativos || [];
  const indices = db.indices || INDICES_PADRAO;
  const metaRendaMensal = Number(db.metaRendaMensal) || 0;
  const metasClasse = db.metasClasse || {};
  const ativoAberto = ativos.find((a) => a.id === ativoAbertoId);

  const salvarMetas = () => {
    const limpo = {};
    Object.keys(rascunhoMetas).forEach((classe) => { const v = Number(rascunhoMetas[classe]); if (v > 0) limpo[classe] = v; });
    const next = { ...db, metasClasse: limpo };
    onChange(next, { tipoOperacao: "edição", entidade: "Meta de Alocação", entidadeId: "metasClasse", detalhe: "Metas de alocação por classe atualizadas" });
    setEditandoMetas(false);
  };

  const salvarBrapiToken = () => {
    const next = { ...db, brapiToken: rascunhoBrapiToken.trim() };
    onChange(next, { tipoOperacao: "edição", entidade: "Token brapi.dev", entidadeId: "brapiToken", detalhe: rascunhoBrapiToken.trim() ? "Token configurado" : "Token removido" });
  };

  const atualizarPrecos = async () => {
    setAtualizandoPrecos(true);
    setErroPrecos("");
    setMensagemPrecos("");
    const atualizacoes = {}; // id do ativo -> { precoAtual, variacaoDiaPct, precoAtualizadoEm }
    try {
      const ativosComTicker = ativosAtivos.filter((a) => CLASSES_COM_TICKER_BRAPI.includes(a.tipo) && a.ticker?.trim());
      const ativosComCripto = ativosAtivos.filter((a) => CLASSES_COM_ID_COINGECKO.includes(a.tipo) && a.coinGeckoId?.trim());

      if (ativosComTicker.length > 0) {
        const tickersUnicos = [...new Set(ativosComTicker.map((a) => a.ticker.trim().toUpperCase()))];
        for (const tk of tickersUnicos) {
          try {
            const token = (db.brapiToken || "").trim();
            const url = `https://brapi.dev/api/quote/${encodeURIComponent(tk)}${token ? `?token=${encodeURIComponent(token)}` : ""}`;
            const resp = await fetch(url);
            const json = await resp.json();
            const r = (json?.results || [])[0];
            if (r && typeof r.regularMarketPrice === "number") {
              const variacaoPct = typeof r.regularMarketChangePercent === "number" ? r.regularMarketChangePercent
                : (typeof r.regularMarketChange === "number" && r.regularMarketPrice - r.regularMarketChange !== 0
                  ? (r.regularMarketChange / (r.regularMarketPrice - r.regularMarketChange)) * 100 : null);
              ativosComTicker.filter((a) => a.ticker.trim().toUpperCase() === tk).forEach((a) => {
                atualizacoes[a.id] = { precoAtual: r.regularMarketPrice, variacaoDiaPct: variacaoPct, precoAtualizadoEm: nowISO() };
              });
            }
          } catch (e) { /* segue tentando os outros tickers mesmo se um falhar */ }
        }
      }

      if (ativosComCripto.length > 0) {
        const idsUnicos = [...new Set(ativosComCripto.map((a) => a.coinGeckoId.trim().toLowerCase()))];
        try {
          const url = `https://api.coingecko.com/api/v3/simple/price?ids=${idsUnicos.map(encodeURIComponent).join(",")}&vs_currencies=brl&include_24hr_change=true`;
          const resp = await fetch(url);
          const json = await resp.json();
          ativosComCripto.forEach((a) => {
            const id = a.coinGeckoId.trim().toLowerCase();
            const d = json?.[id];
            if (d && typeof d.brl === "number") {
              atualizacoes[a.id] = { precoAtual: d.brl, variacaoDiaPct: typeof d.brl_24h_change === "number" ? d.brl_24h_change : null, precoAtualizadoEm: nowISO() };
            }
          });
        } catch (e) { /* CoinGecko fora do ar não impede as cotações da brapi de terem funcionado */ }
      }

      if (ativosComTicker.length === 0 && ativosComCripto.length === 0) {
        setErroPrecos("Nenhum ativo com ticker (Ações/FIIs) ou ID da CoinGecko (Criptomoedas) cadastrado ainda.");
      } else if (Object.keys(atualizacoes).length === 0) {
        setErroPrecos("Não foi possível buscar nenhuma cotação agora — confira os tickers/IDs cadastrados e sua conexão com a internet.");
      } else {
        const next = { ...db, ativos: db.ativos.map((a) => atualizacoes[a.id] ? { ...a, ...atualizacoes[a.id] } : a) };
        onChange(next, { tipoOperacao: "edição", entidade: "Cotações", entidadeId: "atualizacao-precos", detalhe: `${Object.keys(atualizacoes).length} ativo(s) atualizado(s)` });
        const faltaram = ativosComTicker.length + ativosComCripto.length - Object.keys(atualizacoes).length;
        setMensagemPrecos(`${Object.keys(atualizacoes).length} cotação(ões) atualizada(s)${faltaram > 0 ? ` — ${faltaram} não retornaram dado` : ""}.`);
      }
    } catch (e) {
      setErroPrecos("Não foi possível buscar as cotações agora. Tente novamente em instantes.");
    } finally {
      setAtualizandoPrecos(false);
    }
  };

  const salvarAtivo = (dados) => {
    let next = { ...db };
    if (dados.id) {
      next.ativos = next.ativos.map((a) => a.id === dados.id ? { ...a, ...dados } : a);
      onChange(next, { tipoOperacao: "edição", entidade: "Ativo", entidadeId: dados.id, detalhe: dados.nome });
    } else {
      const novo = { ...dados, id: uid(), status: "ativo", registros: [], movimentos: [] };
      next.ativos = [...(next.ativos || []), novo];
      onChange(next, { tipoOperacao: "criação", entidade: "Ativo", entidadeId: novo.id, detalhe: novo.nome });
    }
    setModal(null);
  };

  const alternarStatusAtivo = (ativo) => {
    const novoStatus = ativo.status === "ativo" ? "inativo" : "ativo";
    const next = { ...db, ativos: db.ativos.map((a) => a.id === ativo.id ? { ...a, status: novoStatus } : a) };
    onChange(next, { tipoOperacao: "edição", entidade: "Ativo", entidadeId: ativo.id, detalhe: `${ativo.nome} → ${novoStatus}` });
  };

  const registrarSaldo = (ativoId, { data, saldo }) => {
    const ativoRef = db.ativos.find((a) => a.id === ativoId);
    const novoReg = { id: uid(), data, saldo };
    const next = { ...db, ativos: db.ativos.map((a) => a.id === ativoId ? { ...a, registros: [...(a.registros || []).filter((r) => r.data !== data), novoReg] } : a) };
    onChange(next, { tipoOperacao: "criação", entidade: "Atualização de Saldo", entidadeId: novoReg.id, detalhe: `${ativoRef?.nome || ""}: ${fmtBRL(saldo)} em ${dataBR(data)}` });
  };

  const registrarMovimentoAtivo = (ativoId, { tipo, valor, data }) => {
    const ativoRef = db.ativos.find((a) => a.id === ativoId);
    const novoMov = { id: uid(), tipo, valor, data };
    const next = { ...db, ativos: db.ativos.map((a) => a.id === ativoId ? { ...a, movimentos: [novoMov, ...(a.movimentos || [])] } : a) };
    onChange(next, { tipoOperacao: "criação", entidade: tipo === "aporte" ? "Aporte em Ativo" : "Resgate de Ativo", entidadeId: novoMov.id, detalhe: `${ativoRef?.nome || ""}: ${fmtBRL(valor)}` });
  };

  const excluirRegistroSaldo = (ativoId, registro) => {
    const ativoRef = db.ativos.find((a) => a.id === ativoId);
    const next = { ...db, ativos: db.ativos.map((a) => a.id === ativoId ? { ...a, registros: (a.registros || []).filter((r) => r.id !== registro.id) } : a) };
    onChange(next, { tipoOperacao: "exclusão", entidade: "Atualização de Saldo", entidadeId: registro.id, detalhe: `${ativoRef?.nome || ""}: ${fmtBRL(registro.saldo)} em ${dataBR(registro.data)} (excluída permanentemente)` });
  };

  const excluirMovimentoAtivo = (ativoId, movimento) => {
    const ativoRef = db.ativos.find((a) => a.id === ativoId);
    const next = { ...db, ativos: db.ativos.map((a) => a.id === ativoId ? { ...a, movimentos: (a.movimentos || []).filter((m) => m.id !== movimento.id) } : a) };
    onChange(next, { tipoOperacao: "exclusão", entidade: movimento.tipo === "aporte" ? "Aporte em Ativo" : "Resgate de Ativo", entidadeId: movimento.id, detalhe: `${ativoRef?.nome || ""}: ${fmtBRL(movimento.valor)} (excluído permanentemente)` });
  };

  const salvarIndice = (chave) => {
    const valor = parseFloat(String(rascunhoIndice).replace(",", "."));
    if (isNaN(valor)) { setEditandoIndice(null); return; }
    const next = { ...db, indices: { ...indices, [chave]: { valor, dataRef: hojeISO() } } };
    onChange(next, { tipoOperacao: "edição", entidade: "Índice Econômico", entidadeId: chave, detalhe: `${chave.toUpperCase()} → ${valor}` });
    setEditandoIndice(null);
  };

  const salvarMeta = () => {
    const next = { ...db, metaRendaMensal: rascunhoMeta / 100 };
    onChange(next, { tipoOperacao: "edição", entidade: "Meta de Renda Mensal", entidadeId: "metaRendaMensal", detalhe: fmtBRL(rascunhoMeta / 100) });
    setEditandoMeta(false);
  };

  const excluirAtivo = (ativo) => {
    const next = { ...db, ativos: db.ativos.filter((a) => a.id !== ativo.id) };
    onChange(next, { tipoOperacao: "exclusão", entidade: "Ativo", entidadeId: ativo.id, detalhe: `${ativo.nome} (excluído permanentemente)` });
    setAtivoAbertoId(null);
  };

  if (ativoAberto) {
    return (
      <>
        <AtivoDetalhe
          t={t} ativo={ativoAberto} permiteDeletar={!!db.permiteDeletarMovimentacoes}
          onVoltar={() => setAtivoAbertoId(null)}
          onRegistrarSaldo={(reg) => registrarSaldo(ativoAberto.id, reg)}
          onRegistrarMovimento={(mov) => registrarMovimentoAtivo(ativoAberto.id, mov)}
          onExcluirRegistroSaldo={(reg) => excluirRegistroSaldo(ativoAberto.id, reg)}
          onExcluirMovimento={(mov) => excluirMovimentoAtivo(ativoAberto.id, mov)}
          onEditar={() => setModal({ dado: ativoAberto })}
          onAlternarStatus={() => alternarStatusAtivo(ativoAberto)}
          onExcluir={() => excluirAtivo(ativoAberto)}
        />
        {modal && <ModalAtivo t={t} dado={modal.dado} ativosExistentes={ativos} onClose={() => setModal(null)} onSave={salvarAtivo} />}
      </>
    );
  }

  const fimMes = (ano, mes) => { const u = new Date(ano, mes + 1, 0); return `${u.getFullYear()}-${String(u.getMonth() + 1).padStart(2, "0")}-${String(u.getDate()).padStart(2, "0")}`; };
  const fimMesAtual = fimMes(anoSel, mesSel);
  const mesAnteriorData = new Date(anoSel, mesSel - 1, 1);
  const fimMesAnterior = fimMes(mesAnteriorData.getFullYear(), mesAnteriorData.getMonth());

  const ativosAtivos = ativos.filter((a) => a.status !== "inativo");
  const totalAtual = ativosAtivos.reduce((s, a) => s + saldoAtivoNaData(a, fimMesAtual), 0);
  const totalAnterior = ativosAtivos.reduce((s, a) => s + saldoAtivoNaData(a, fimMesAnterior), 0);
  const variacaoCarteira = totalAnterior > 0 ? ((totalAtual - totalAnterior) / totalAnterior) * 100 : null;
  // Rendimento = valorização real (desconta aportes e soma resgates feitos no mês)
  const rendimentoMes = ativosAtivos.reduce((s, a) => s + rendimentoAtivoNoPeriodo(a, fimMesAnterior, fimMesAtual), 0);
  // Quanto cada ativo contribuiu para o rendimento do mês (só ativos com saldo atualizado no mês)
  const detalheRendimentoMes = ativosAtivos
    .map((a) => ({ ativo: a, d: detalheRendimentoAtivo(a, fimMesAnterior, fimMesAtual) }))
    .filter((x) => x.d)
    .sort((x, y) => Math.abs(y.d.rendimento) - Math.abs(x.d.rendimento));
  const ativosSemAtualizacaoMes = ativosAtivos.filter((a) => (a.registros || []).length > 0 && !detalheRendimentoAtivo(a, fimMesAnterior, fimMesAtual)).length;
  const grauIndependencia = metaRendaMensal > 0 ? (rendimentoMes / metaRendaMensal) * 100 : null;

  // Rendimento (R$) e Grau (%) nos últimos 12 meses
  const dadosRendimento = Array.from({ length: 12 }, (_, i) => {
    const d = new Date(anoSel, mesSel - 11 + i, 1);
    const fimA = fimMes(d.getFullYear(), d.getMonth());
    const dAnt = new Date(d.getFullYear(), d.getMonth() - 1, 1);
    const fimAnt = fimMes(dAnt.getFullYear(), dAnt.getMonth());
    const rendimento = ativosAtivos.reduce((s, a) => s + rendimentoAtivoNoPeriodo(a, fimAnt, fimA), 0);
    const grau = metaRendaMensal > 0 ? Math.round((rendimento / metaRendaMensal) * 100) : null;
    return { mes: `${MESES[d.getMonth()]} ${d.getFullYear()}`, rendimento, grau };
  });

  // Composição: Renda Fixa x Renda Variável
  const TIPOS_RENDA_FIXA = ["Renda Fixa", "Tesouro Direto"];
  const totalRendaFixa = ativosAtivos.filter((a) => TIPOS_RENDA_FIXA.includes(a.tipo)).reduce((s, a) => s + saldoAtivo(a), 0);
  const totalRendaVariavel = ativosAtivos.filter((a) => !TIPOS_RENDA_FIXA.includes(a.tipo)).reduce((s, a) => s + saldoAtivo(a), 0);
  const totalCarteira = totalRendaFixa + totalRendaVariavel;
  const dadosComposicao = [
    { nome: "Renda Fixa", pct: totalCarteira > 0 ? (totalRendaFixa / totalCarteira) * 100 : 0, cor: t.primary },
    { nome: "Renda Variável", pct: totalCarteira > 0 ? (totalRendaVariavel / totalCarteira) * 100 : 0, cor: t.danger },
    { nome: "Total", pct: totalCarteira > 0 ? 100 : 0, cor: t.accent }
  ];

  // Agrupamento por classe de ativo — usado na lista agrupada e no gráfico de pizza
  const PALETA_CLASSES = [t.primary, t.accent, t.danger, "#4A3AA7", "#1BAF7A", "#E87BA4", "#E34948"];
  const dadosPorClasse = TIPOS_ATIVO.map((classe, i) => {
    const doGrupo = ativosAtivos.filter((a) => a.tipo === classe);
    const valorTotal = doGrupo.reduce((s, a) => s + saldoAtivo(a), 0);
    return {
      classe, Icone: ICONE_TIPO_ATIVO[classe] || TrendingUp, cor: PALETA_CLASSES[i % PALETA_CLASSES.length],
      qtd: doGrupo.length, valorTotal, pct: totalCarteira > 0 ? (valorTotal / totalCarteira) * 100 : 0,
      ativos: doGrupo
    };
  }).filter((g) => g.qtd > 0);
  // Ativos com um "tipo" que não bate com nenhuma das 7 classes atuais (ex: cadastrados antes da lista mudar)
  // ainda entram nos totais gerais da carteira, então precisam aparecer em algum grupo — não podem ficar escondidos.
  const semClasseDoGrupo = ativosAtivos.filter((a) => !TIPOS_ATIVO.includes(a.tipo));
  if (semClasseDoGrupo.length > 0) {
    const valorTotal = semClasseDoGrupo.reduce((s, a) => s + saldoAtivo(a), 0);
    dadosPorClasse.push({
      classe: "Sem classe definida", Icone: AlertTriangle, cor: t.textMuted,
      qtd: semClasseDoGrupo.length, valorTotal, pct: totalCarteira > 0 ? (valorTotal / totalCarteira) * 100 : 0,
      ativos: semClasseDoGrupo
    });
  }
  const classesParaListar = filtroClasseLista ? dadosPorClasse.filter((g) => g.classe === filtroClasseLista) : dadosPorClasse;

  // Sugestão de Aportes — compara % atual x % ideal (metasClasse) por classe, distribui o aporte informado
  // e, dentro de cada classe sugerida, sugere quais ativos já cadastrados receberem o valor.
  const somaMetas = Object.values(metasClasse).reduce((s, v) => s + (Number(v) || 0), 0);
  const aporte = aporteCentavos / 100;
  const sugestaoClasses = sugerirAportePorClasse(dadosPorClasse, metasClasse, aporte, totalCarteira)
    .map((s) => ({ ...s, ativosSugeridos: sugerirAporteAtivosDaClasse((dadosPorClasse.find((g) => g.classe === s.classe)?.ativos) || [], s.valorSugerido) }));

  // Evolução do patrimônio: base = valor líquido aplicado (aportes − resgates) | topo = ganho de capital (valorização)
  const construirBucketsMensais = (qtdMeses) => Array.from({ length: qtdMeses }, (_, i) => {
    const d = new Date(hoje.getFullYear(), hoje.getMonth() - (qtdMeses - 1 - i), 1);
    const fimA = fimMes(d.getFullYear(), d.getMonth());
    const aplicado = ativosAtivos.reduce((s, a) => s + valorAplicadoNaData(a, fimA), 0);
    const saldo = ativosAtivos.reduce((s, a) => s + saldoAtivoNaData(a, fimA), 0);
    return { label: `${MESES[d.getMonth()]}/${String(d.getFullYear()).slice(qtdMeses > 24 ? 2 : 0)}`, aplicado, ganho: saldo - aplicado, saldo };
  });
  const construirBucketsDiarios = () => {
    const ultimoDia = hoje.getDate();
    return Array.from({ length: ultimoDia }, (_, i) => {
      const d = new Date(hoje.getFullYear(), hoje.getMonth(), i + 1);
      const dataISO = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
      const aplicado = ativosAtivos.reduce((s, a) => s + valorAplicadoNaData(a, dataISO), 0);
      const saldo = ativosAtivos.reduce((s, a) => s + saldoAtivoNaData(a, dataISO), 0);
      return { label: String(i + 1), aplicado, ganho: saldo - aplicado, saldo };
    });
  };
  const dadosEvolucaoPatrimonio = periodoEvolucao === "mesAtual" ? construirBucketsDiarios()
    : periodoEvolucao === "10a" ? construirBucketsMensais(120)
    : periodoEvolucao === "5a" ? construirBucketsMensais(60)
    : periodoEvolucao === "2a" ? construirBucketsMensais(24)
    : construirBucketsMensais(12);

  // Pizza: "Tudo" mostra % por classe; filtrando uma classe, mostra % por ativo dentro dela
  const PALETA_ATIVOS = [t.primary, t.accent, t.danger, "#4A3AA7", "#1BAF7A", "#E87BA4", "#E34948", "#008300"];
  const dadosPizzaClasses = filtroClassePizza === ""
    ? dadosPorClasse.map((g) => ({ name: g.classe, value: g.valorTotal, color: g.cor }))
    : (() => {
        const grupo = dadosPorClasse.find((g) => g.classe === filtroClassePizza);
        return grupo ? grupo.ativos.map((a, i) => ({ name: a.nome, value: saldoAtivo(a), color: PALETA_ATIVOS[i % PALETA_ATIVOS.length] })) : [];
      })();

  // Por instituição financeira
  const PALETA_INST = [t.danger, t.primary, "#4A3AA7", t.accent, "#1BAF7A", "#E87BA4"];
  const mapaInst = new Map();
  ativosAtivos.forEach((a) => {
    const nome = (a.instituicaoFinanceira || "Não informado").trim().toUpperCase() || "NÃO INFORMADO";
    mapaInst.set(nome, (mapaInst.get(nome) || 0) + saldoAtivo(a));
  });
  const dadosInstituicao = Array.from(mapaInst.entries())
    .filter(([, valor]) => valor > 0)
    .map(([nome, valor], i) => ({ name: nome, value: valor, color: PALETA_INST[i % PALETA_INST.length] }));

  const indiceRows = [
    { chave: "selic", label: "SELIC (meta a.a.)", tipo: "pct" },
    { chave: "cdi", label: "CDI (a.a.)", tipo: "pct" },
    { chave: "ipca", label: "IPCA (12 meses)", tipo: "pct" },
    { chave: "dolar", label: "Dólar (USD/BRL)", tipo: "num" },
    { chave: "bitcoin", label: "Bitcoin (BTC/BRL)", tipo: "moeda" }
  ];
  const ultimaAtualizacaoIndices = Object.values(indices).map((i) => i.dataRef).sort().reverse()[0];

  return (
    <div>
      <div className="no-print" style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12, marginBottom: 16 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 6, background: t.surface, border: `1px solid ${t.border}`, borderRadius: 10, padding: 4, boxShadow: t.shadow }}>
          <select value={mesSel} onChange={(e) => setMesSel(Number(e.target.value))} style={{ ...selectStyle(t), border: "none", padding: "6px 8px", fontWeight: 600, fontSize: 13, minWidth: 118, flex: "none" }}>
            {MESES_LONGOS.map((m, i) => <option key={m} value={i}>{m}</option>)}
          </select>
          <div style={{ width: 1, height: 18, background: t.border }} />
          <select value={anoSel} onChange={(e) => setAnoSel(Number(e.target.value))} style={{ ...selectStyle(t), border: "none", padding: "6px 8px", fontWeight: 600, fontSize: 13, minWidth: 66, flex: "none" }}>
            {Array.from({ length: 6 }, (_, i) => hoje.getFullYear() - 3 + i).map((a) => <option key={a} value={a}>{a}</option>)}
          </select>
        </div>
        <button onClick={() => setModal({})} style={btnPrimary(t)}><Plus size={15} /> Novo Ativo</button>
      </div>

      <div className="no-print" style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 14 }}>
        <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 4 }}>
          <SectionTitle t={t} title="Sugestão de Aportes" icon={Wand2} />
          <button onClick={() => { setRascunhoMetas({ ...metasClasse }); setRascunhoBrapiToken(db.brapiToken || ""); setEditandoMetas(true); }} style={{ ...btnGhost(t), fontSize: 12 }}>
            <Pencil size={12} /> Metas de alocação
          </button>
        </div>
        <p style={{ fontSize: 12, color: t.textMuted, margin: "-2px 0 14px", maxWidth: 640 }}>
          Compara sua alocação atual com as metas por classe, informe quanto vai aportar e veja em quais classes — e em quais ativos dentro delas — o valor deve entrar para buscar o balanceamento ideal.
        </p>

        {somaMetas === 0 ? (
          <EmptyState t={t} text='Nenhuma meta de alocação definida ainda. Clique em "Metas de alocação" acima para começar (ex: Renda Fixa 40%, Ações 30%, FIIs 20%, Criptomoedas 10%).' />
        ) : (
          <>
            <div style={{ display: "flex", flexWrap: "wrap", gap: 16, alignItems: "flex-end", marginBottom: 16, paddingBottom: 16, borderBottom: `1px solid ${t.border}` }}>
              <Field label="Valor a aportar" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
                <CurrencyInput t={t} centavos={aporteCentavos} onChange={setAporteCentavos} placeholder="0,00" />
              </Field>
              <button onClick={atualizarPrecos} disabled={atualizandoPrecos} style={{ ...btnGhost(t), opacity: atualizandoPrecos ? 0.6 : 1 }}>
                {atualizandoPrecos ? <Loader2 size={13} className="spin" /> : <RefreshCw size={13} />} Atualizar preços do dia
              </button>
              {mensagemPrecos && <span style={{ fontSize: 11.5, color: t.primary }}>{mensagemPrecos}</span>}
              {erroPrecos && <span style={{ fontSize: 11.5, color: t.danger }}>{erroPrecos}</span>}
            </div>

            {aporte <= 0 ? (
              <EmptyState t={t} text="Informe o valor que vai aportar acima para ver a sugestão de distribuição." />
            ) : sugestaoClasses.length === 0 ? (
              <EmptyState t={t} text="Sua carteira já está alinhada com as metas definidas — não há classe atrasada para priorizar com esse aporte." />
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                {sugestaoClasses.map((s) => {
                  const grupo = dadosPorClasse.find((g) => g.classe === s.classe);
                  const Icone = grupo?.Icone || TrendingUp;
                  const cor = grupo?.cor || t.primary;
                  const expandida = classeExpandidaSugestao === s.classe;
                  return (
                    <div key={s.classe} style={{ border: `1px solid ${t.border}`, borderRadius: 12, overflow: "hidden" }}>
                      <button onClick={() => setClasseExpandidaSugestao(expandida ? null : s.classe)} style={{ width: "100%", display: "flex", alignItems: "center", gap: 12, padding: 14, background: "none", border: "none", cursor: "pointer", textAlign: "left" }}>
                        <div style={{ width: 34, height: 34, borderRadius: 9, background: `${cor}18`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                          <Icone size={15} color={cor} />
                        </div>
                        <div style={{ flex: 1, minWidth: 120 }}>
                          <div style={{ fontWeight: 700, fontSize: 13.5 }}>{s.classe}</div>
                          <div style={{ fontSize: 11, color: t.textMuted }}>{s.pctAtual.toFixed(1)}% atual → {s.pctFuturo.toFixed(1)}% após aportar (meta {s.pctIdeal.toFixed(0)}%)</div>
                        </div>
                        <div className="mono" style={{ fontSize: 15, fontWeight: 700, color: cor, flexShrink: 0 }}>{fmtBRL(s.valorSugerido)}</div>
                        <ChevronRight size={15} style={{ transform: expandida ? "rotate(90deg)" : "none", transition: "transform .15s", flexShrink: 0, color: t.textMuted }} />
                      </button>
                      {expandida && (
                        <div style={{ borderTop: `1px solid ${t.border}`, padding: "10px 14px 14px" }}>
                          {s.ativosSugeridos.length === 0 ? (
                            <p style={{ fontSize: 12, color: t.textMuted, margin: 0 }}>Nenhum ativo cadastrado nessa classe ainda — cadastre um novo ativo em "{s.classe}" para aportar aqui.</p>
                          ) : (
                            <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                              {s.ativosSugeridos.map((r) => (
                                <div key={r.ativo.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, fontSize: 12.5 }}>
                                  <div style={{ minWidth: 0 }}>
                                    <div style={{ fontWeight: 600, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.ativo.nome}</div>
                                    <div style={{ fontSize: 10.5, color: t.textMuted, display: "flex", gap: 6, alignItems: "center" }}>
                                      {fmtBRL(r.valorAtual)} hoje
                                      {typeof r.ativo.precoAtual === "number" && (
                                        <span style={{ color: typeof r.ativo.variacaoDiaPct === "number" ? (r.ativo.variacaoDiaPct >= 0 ? t.primary : t.danger) : t.textMuted, fontWeight: 600 }}>
                                          · cotação {fmtBRL(r.ativo.precoAtual)}{typeof r.ativo.variacaoDiaPct === "number" ? ` (${r.ativo.variacaoDiaPct >= 0 ? "+" : ""}${r.ativo.variacaoDiaPct.toFixed(2)}% hoje)` : ""}
                                        </span>
                                      )}
                                    </div>
                                  </div>
                                  <div className="mono" style={{ fontWeight: 700, fontSize: 13, flexShrink: 0 }}>{fmtBRL(r.valorSugerido)}</div>
                                </div>
                              ))}
                            </div>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </>
        )}

        {editandoMetas && (
          <ModalShell t={t} title="Metas de Alocação por Classe" onClose={() => setEditandoMetas(false)}>
            <p style={{ fontSize: 12, color: t.textMuted, marginBottom: 14 }}>Quanto (%) da sua carteira você quer ter em cada classe. Não precisa preencher todas — deixe 0 nas que não usa.</p>
            <div style={{ display: "flex", flexDirection: "column", gap: 10, marginBottom: 6 }}>
              {TIPOS_ATIVO.map((classe) => (
                <div key={classe} style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <span style={{ flex: 1, fontSize: 13 }}>{classe}</span>
                  <input
                    type="number" min="0" max="100" step="1"
                    value={rascunhoMetas[classe] ?? ""}
                    onChange={(e) => setRascunhoMetas((prev) => ({ ...prev, [classe]: e.target.value }))}
                    style={{ ...inputStyle(t), width: 70, border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", textAlign: "right" }}
                    placeholder="0"
                  />
                  <span style={{ fontSize: 12, color: t.textMuted, width: 12 }}>%</span>
                </div>
              ))}
            </div>
            {(() => {
              const soma = Object.values(rascunhoMetas).reduce((s, v) => s + (Number(v) || 0), 0);
              return <p style={{ fontSize: 12, fontWeight: 600, color: soma === 100 ? t.primary : t.danger, marginBottom: 14 }}>Soma atual: {soma}% {soma !== 100 ? "(o ideal é somar 100%)" : ""}</p>;
            })()}

            <div style={{ borderTop: `1px solid ${t.border}`, paddingTop: 14, marginTop: 4 }}>
              <Field label="Token brapi.dev (opcional)" t={t} icon={<RefreshCw size={14} />}>
                <input value={rascunhoBrapiToken} onChange={(e) => setRascunhoBrapiToken(e.target.value)} style={inputStyle(t)} placeholder="Cole aqui seu token gratuito" />
              </Field>
              <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 14px" }}>
                Necessário para cotação automática de Ações e FIIs (crie grátis em brapi.dev/dashboard). Fica salvo nos seus dados e é usado só pelo seu navegador — como o app não tem servidor próprio, evite usar aqui um token que você usa em outro sistema importante.
              </p>
              <button onClick={salvarBrapiToken} style={{ ...btnGhost(t), width: "100%", justifyContent: "center", marginBottom: 10 }}>Salvar token</button>
            </div>

            <button onClick={salvarMetas} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center" }}>
              <Check size={15} /> Salvar metas
            </button>
          </ModalShell>
        )}
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.6fr 1fr", gap: 14, marginBottom: 14 }}>
        <ChartCard t={t} title="Evolução do Patrimônio" subtitle="Valor aplicado (aportes líquidos) + ganho de capital (valorização)">
          <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 12 }}>
            {[
              { v: "10a", label: "10 anos" }, { v: "5a", label: "5 anos" }, { v: "2a", label: "2 anos" },
              { v: "12m", label: "12 meses" }, { v: "mesAtual", label: "Mês atual" }
            ].map((op) => (
              <button key={op.v} onClick={() => setPeriodoEvolucao(op.v)}
                style={{ padding: "6px 12px", borderRadius: 8, border: `1px solid ${periodoEvolucao === op.v ? t.primary : t.border}`, background: periodoEvolucao === op.v ? `${t.primary}18` : "transparent", color: periodoEvolucao === op.v ? t.primary : t.textMuted, fontWeight: 600, fontSize: 11.5 }}>
                {op.label}
              </button>
            ))}
          </div>
          {dadosEvolucaoPatrimonio.every((d) => d.saldo === 0) ? <EmptyChart t={t} /> : (
            <div style={{ overflowX: "auto", overflowY: "hidden" }}>
              <div style={{ minWidth: Math.max(360, dadosEvolucaoPatrimonio.length * 30) }}>
                <ResponsiveContainer width="100%" height={260}>
                  <BarChart data={dadosEvolucaoPatrimonio}>
                    <CartesianGrid stroke={t.border} vertical={false} />
                    <XAxis dataKey="label" tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={{ stroke: t.border }} tickLine={false} interval="preserveStartEnd" />
                    <YAxis tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={false} tickLine={false} />
                    <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }}
                      formatter={(v, name) => [fmtBRL(v), name === "aplicado" ? "Valor aplicado" : "Ganho de capital"]} />
                    <Legend wrapperStyle={{ fontSize: 12, color: t.text }} formatter={(v) => v === "aplicado" ? "Valor aplicado" : "Ganho de capital"} />
                    <Bar dataKey="aplicado" stackId="patrimonio" fill={t.primary} radius={[0, 0, 0, 0]} isAnimationActive={false} />
                    <Bar dataKey="ganho" stackId="patrimonio" fill={t.accent} radius={[4, 4, 0, 0]} isAnimationActive={false}>
                      {dadosEvolucaoPatrimonio.map((d, i) => <Cell key={i} fill={d.ganho >= 0 ? t.accent : t.danger} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}
        </ChartCard>

        <ChartCard t={t} title="Composição por Classe" subtitle="% da carteira">
          <select value={filtroClassePizza} onChange={(e) => setFiltroClassePizza(e.target.value)} style={{ ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12, marginBottom: 8, width: "100%" }}>
            <option value="">Tudo (por classe)</option>
            {dadosPorClasse.map((g) => <option key={g.classe} value={g.classe}>{g.classe}</option>)}
          </select>
          {dadosPizzaClasses.length === 0 ? <EmptyChart t={t} /> : (
            <>
              <ResponsiveContainer width="100%" height={190}>
                <PieChart>
                  <Pie
                    data={dadosPizzaClasses} dataKey="value" nameKey="name" innerRadius={50} outerRadius={78} paddingAngle={3} isAnimationActive={false}
                    label={({ cx, cy, midAngle, innerRadius, outerRadius, percent }) => {
                      const RADIAN = Math.PI / 180;
                      const raio = innerRadius + (outerRadius - innerRadius) * 0.6;
                      const x = cx + raio * Math.cos(-midAngle * RADIAN);
                      const y = cy + raio * Math.sin(-midAngle * RADIAN);
                      return (
                        <text x={x} y={y} fill="#fff" fontSize={10.5} fontWeight={700} textAnchor="middle" dominantBaseline="central">
                          {(percent * 100).toFixed(0)}%
                        </text>
                      );
                    }}
                    labelLine={false}
                  >
                    {dadosPizzaClasses.map((d, i) => <Cell key={i} fill={d.color} />)}
                  </Pie>
                  <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                </PieChart>
              </ResponsiveContainer>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 8, justifyContent: "center", marginTop: 4 }}>
                {dadosPizzaClasses.map((d) => (
                  <span key={d.name} style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 11 }}>
                    <span style={{ width: 8, height: 8, borderRadius: "50%", background: d.color }} /> {d.name}
                  </span>
                ))}
              </div>
            </>
          )}
        </ChartCard>
      </div>

      <ChartCard t={t} title="Rendimentos nos Últimos 12 Meses" subtitle="Rendimento em R$ e Grau de Independência Financeira (%)">
        <ResponsiveContainer width="100%" height={230}>
          <ComposedChart data={dadosRendimento}>
            <CartesianGrid stroke={t.border} vertical={false} />
            <XAxis dataKey="mes" tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={{ stroke: t.border }} tickLine={false} />
            <YAxis yAxisId="reais" tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={false} tickLine={false} />
            <YAxis yAxisId="pct" orientation="right" tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={false} tickLine={false} unit="%" />
            <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v, name) => name === "Grau" ? `${v}%` : fmtBRL(v)} />
            <Legend wrapperStyle={{ fontSize: 12, color: t.text }} />
            <Line yAxisId="reais" type="monotone" dataKey="rendimento" name="Rendimento" stroke={t.primary} strokeWidth={2} dot={{ r: 3 }} isAnimationActive={false} />
            {metaRendaMensal > 0 && <Line yAxisId="pct" type="monotone" dataKey="grau" name="Grau" stroke={t.accent} strokeWidth={2} dot={{ r: 3 }} isAnimationActive={false} />}
          </ComposedChart>
        </ResponsiveContainer>
        {metaRendaMensal === 0 && <p style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>Defina sua meta de renda mensal abaixo para ver a linha de "Grau" neste gráfico.</p>}
      </ChartCard>

      <div style={{ marginTop: 14 }} />
      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.6fr 1fr", gap: 14 }}>
        <ChartCard t={t} title="Composição da Carteira de Investimentos" subtitle="Renda Fixa x Renda Variável">
          {totalCarteira === 0 ? <EmptyChart t={t} /> : (
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={dadosComposicao}>
                <CartesianGrid stroke={t.border} vertical={false} />
                <XAxis dataKey="nome" tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={{ stroke: t.border }} tickLine={false} />
                <YAxis tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} unit="%" />
                <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => `${v.toFixed(1)}%`} />
                <Bar dataKey="pct" radius={[6, 6, 0, 0]} isAnimationActive={false}>
                  {dadosComposicao.map((d, i) => <Cell key={i} fill={d.cor} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </ChartCard>

        <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
          <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "16px 18px", boxShadow: t.shadow, flex: 1, display: "flex", flexDirection: "column", justifyContent: "center" }}>
            <div style={{ fontSize: 12.5, color: t.textMuted, fontWeight: 600, marginBottom: 8 }}>Total investido ({MESES_LONGOS[mesSel]})</div>
            <div className="mono" style={{ fontSize: 21, fontWeight: 700 }}>{fmtBRL(totalAtual)}</div>
          </div>
          <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "16px 18px", boxShadow: t.shadow, flex: 1, display: "flex", flexDirection: "column", justifyContent: "center" }}>
            <div style={{ fontSize: 12.5, color: t.textMuted, fontWeight: 600, marginBottom: 8 }}>Variação da carteira no mês</div>
            <div className="mono" style={{ fontSize: 21, fontWeight: 700, color: variacaoCarteira == null ? t.text : (variacaoCarteira >= 0 ? t.primary : t.danger) }}>
              {variacaoCarteira == null ? "—" : `${variacaoCarteira >= 0 ? "+" : ""}${variacaoCarteira.toFixed(2)}%`}
            </div>
          </div>
          <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "16px 18px", boxShadow: t.shadow, flex: 1, display: "flex", flexDirection: "column", justifyContent: "center" }}>
            <div style={{ fontSize: 12.5, color: t.textMuted, fontWeight: 600, marginBottom: 8 }}>Ativos cadastrados</div>
            <div className="mono" style={{ fontSize: 21, fontWeight: 700 }}>{ativosAtivos.length}</div>
          </div>
        </div>
      </div>

      <div style={{ marginTop: 14 }} />
      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1.3fr", gap: 14 }}>
        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
            <SectionTitle t={t} title="Grau de Independência Financeira" icon={Target} />
            <button onClick={() => { setEditandoMeta(true); setRascunhoMeta(Math.round(metaRendaMensal * 100)); }} style={{ background: "none", border: "none", color: t.textMuted, display: "flex" }}><Pencil size={13} /></button>
          </div>
          {metaRendaMensal === 0 ? (
            <EmptyState t={t} text="Defina sua meta de renda mensal (o quanto seus investimentos precisam gerar por mês) clicando no lápis acima." />
          ) : (
            <>
              <div className="mono" style={{ fontSize: 30, fontWeight: 700, color: grauIndependencia >= 100 ? t.primary : t.text }}>
                {grauIndependencia == null ? "—" : `${grauIndependencia.toLocaleString("pt-BR", { minimumFractionDigits: 1, maximumFractionDigits: 1 })}%`}
              </div>
              <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 12 }}>da meta de renda mensal atingida em {MESES_LONGOS[mesSel]}</div>
              <div style={{ height: 8, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden", marginBottom: 10 }}>
                <div style={{ height: "100%", width: `${Math.max(0, Math.min(100, grauIndependencia || 0))}%`, background: t.primary, borderRadius: 6 }} />
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11.5, color: t.textMuted }}>
                <span>Rendimento do mês: <strong className="mono" style={{ color: t.text }}>{fmtBRL(rendimentoMes)}</strong></span>
                <span>Meta: <strong className="mono" style={{ color: t.text }}>{fmtBRL(metaRendaMensal)}</strong></span>
              </div>
            </>
          )}

          <div style={{ marginTop: 16, paddingTop: 12, borderTop: `1px solid ${t.border}` }}>
            <div style={{ fontSize: 12, fontWeight: 700, color: t.textMuted, marginBottom: 8 }}>Rendimento por ativo em {MESES_LONGOS[mesSel]}</div>
            {detalheRendimentoMes.length === 0 ? (
              <div style={{ fontSize: 12, color: t.textMuted }}>Nenhum ativo com saldo atualizado neste mês ainda.</div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", maxHeight: 260, overflowY: "auto" }}>
                {detalheRendimentoMes.map(({ ativo, d }) => (
                  <button key={ativo.id} onClick={() => setAtivoAbertoId(ativo.id)} title="Abrir ativo"
                    style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, padding: "8px 0", background: "none", border: "none", borderBottom: `1px solid ${t.border}`, textAlign: "left", color: t.text, cursor: "pointer" }}>
                    <span style={{ minWidth: 0 }}>
                      <span style={{ display: "block", fontSize: 12.5, fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{ativo.nome}</span>
                      <span className="mono" style={{ display: "block", fontSize: 10.5, color: t.textMuted }}>
                        {fmtBRL(d.saldoIni)} ({dataBR(d.dataIni)}) → {fmtBRL(d.saldoFim)} ({dataBR(d.dataFim)}){d.fluxo !== 0 ? ` · ${d.fluxo > 0 ? "aportes" : "resgates"} ${fmtBRL(Math.abs(d.fluxo))}` : ""}
                      </span>
                    </span>
                    <span className="mono" style={{ fontSize: 13, fontWeight: 700, flexShrink: 0, color: d.rendimento >= 0 ? t.primary : t.danger }}>
                      {d.rendimento >= 0 ? "+" : "−"}{fmtBRL(Math.abs(d.rendimento))}
                    </span>
                  </button>
                ))}
              </div>
            )}
            {ativosSemAtualizacaoMes > 0 && (
              <div style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>
                {ativosSemAtualizacaoMes} ativo(s) ainda sem saldo atualizado em {MESES_LONGOS[mesSel]} — contam como R$ 0,00 até você registrar o saldo do fim do mês.
              </div>
            )}
          </div>
        </div>

        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
          <SectionTitle t={t} title="Indicadores do Banco Central" icon={Percent} />
          <div style={{ fontSize: 11, color: t.textMuted, marginBottom: 10 }}>Última atualização: {ultimaAtualizacaoIndices ? dataBR(ultimaAtualizacaoIndices) : "—"}</div>
          <div>
            {indiceRows.map((row) => {
              const ind = indices[row.chave] || { valor: 0, dataRef: null };
              const valorFmt = row.tipo === "moeda" ? fmtBRL(ind.valor) : row.tipo === "pct" ? `${ind.valor.toLocaleString("pt-BR", { minimumFractionDigits: 2 })}% a.a` : ind.valor.toLocaleString("pt-BR", { minimumFractionDigits: 2 });
              return (
                <div key={row.chave} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "10px 0", borderBottom: `1px solid ${t.border}` }}>
                  <span style={{ fontSize: 13, fontWeight: 500 }}>{row.label}</span>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span className="mono" style={{ fontSize: 13, fontStyle: "italic" }}>{valorFmt}</span>
                    <button onClick={() => { setEditandoIndice(row.chave); setRascunhoIndice(String(ind.valor)); }} title="Atualizar" style={{ background: "none", border: "none", color: t.textMuted, display: "flex" }}><Pencil size={12} /></button>
                  </div>
                </div>
              );
            })}
          </div>
          <p style={{ fontSize: 10.5, color: t.textMuted, marginTop: 10 }}>Este ambiente não busca valores na internet automaticamente — atualize manualmente clicando no lápis de cada linha.</p>
        </div>
      </div>

      {editandoIndice && (
        <ModalShell t={t} title={`Atualizar ${editandoIndice.toUpperCase()}`} onClose={() => setEditandoIndice(null)}>
          <Field label="Novo valor" t={t} icon={<Percent size={14} />}>
            <input type="text" inputMode="decimal" value={rascunhoIndice} onChange={(e) => setRascunhoIndice(e.target.value)} style={inputStyle(t)} placeholder="0,00" />
          </Field>
          <button onClick={() => salvarIndice(editandoIndice)} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8 }}>
            <Check size={15} /> Salvar
          </button>
        </ModalShell>
      )}

      {editandoMeta && (
        <ModalShell t={t} title="Meta de Renda Mensal" onClose={() => setEditandoMeta(false)}>
          <p style={{ fontSize: 12, color: t.textMuted, marginBottom: 12 }}>Quanto você quer que seus investimentos gerem de renda por mês (sua meta de independência financeira)?</p>
          <Field label="Meta mensal" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
            <CurrencyInput t={t} centavos={rascunhoMeta} onChange={setRascunhoMeta} />
          </Field>
          <button onClick={salvarMeta} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8 }}>
            <Check size={15} /> Salvar
          </button>
        </ModalShell>
      )}

      <div style={{ marginBottom: 12 }}>
        <select value={filtroClasseLista} onChange={(e) => setFiltroClasseLista(e.target.value)} style={{ ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "8px 10px", fontSize: 12.5, width: "100%", maxWidth: 280 }}>
          <option value="">Todas as classes</option>
          {dadosPorClasse.map((g) => <option key={g.classe} value={g.classe}>{g.classe}</option>)}
        </select>
      </div>

      {ativos.length === 0 ? (
        <EmptyState t={t} text="Nenhum ativo cadastrado ainda. Clique em “Novo Ativo” para começar." />
      ) : classesParaListar.length === 0 ? (
        <EmptyState t={t} text="Nenhum ativo nessa classe ainda." />
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 10, marginBottom: 20 }}>
          {classesParaListar.map((g) => {
            const Icone = g.Icone;
            const expandida = classeExpandida === g.classe;
            return (
              <div key={g.classe} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, boxShadow: t.shadow, overflow: "hidden" }}>
                <style>{`@media (max-width:640px){.inv-linha{flex-wrap:wrap}.inv-stats{order:3;flex-basis:100%!important;display:grid!important;grid-template-columns:repeat(3,1fr);row-gap:10px;column-gap:8px;padding-top:4px;border-top:1px solid ${t.border}}.inv-stats>div{text-align:left!important;padding-top:6px}.inv-valor{grid-column:span 2}.inv-nome{flex:1 1 auto!important}}`}</style>
                <button className="inv-linha" onClick={() => setClasseExpandida(expandida ? null : g.classe)} style={{ width: "100%", display: "flex", alignItems: "center", gap: 12, padding: 16, background: "none", border: "none", cursor: "pointer", textAlign: "left" }}>
                  <div style={{ width: 36, height: 36, borderRadius: 9, background: `${g.cor}18`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                    <Icone size={16} color={g.cor} />
                  </div>
                  <span className="inv-nome" style={{ fontWeight: 700, fontSize: 14, flex: "0 0 auto", minWidth: 100, color: t.text }}>{g.classe}</span>
                  <div className="inv-stats" style={{ display: "flex", flex: 1, justifyContent: "flex-end", gap: 22, flexWrap: "wrap" }}>
                    <div style={{ textAlign: "right" }}>
                      <div style={{ fontSize: 10.5, color: t.textMuted }}>Ativos</div>
                      <div className="mono" style={{ fontSize: 13, fontWeight: 600, color: t.text }}>{g.qtd}</div>
                    </div>
                    <div className="inv-valor" style={{ textAlign: "right" }}>
                      <div style={{ fontSize: 10.5, color: t.textMuted }}>Valor total</div>
                      <div className="mono" style={{ fontSize: 13, fontWeight: 600, color: t.text }}>{fmtBRL(g.valorTotal)}</div>
                    </div>
                    <div style={{ textAlign: "right" }}>
                      <div style={{ fontSize: 10.5, color: t.textMuted }}>% carteira</div>
                      <div className="mono" style={{ fontSize: 13, fontWeight: 600, color: g.cor }}>{g.pct.toFixed(1)}%</div>
                    </div>
                    {(() => {
                      // % ideal (Metas de alocação) logo após o % atual, com a diferença em pontos percentuais
                      const temMeta = metasClasse[g.classe] !== undefined && metasClasse[g.classe] !== null && metasClasse[g.classe] !== "";
                      const ideal = temMeta ? Number(metasClasse[g.classe]) || 0 : null;
                      const dif = ideal != null ? g.pct - ideal : null;
                      const corDif = dif == null ? t.textMuted : Math.abs(dif) < 0.5 ? t.primary : dif > 0 ? t.accent : t.danger;
                      return (
                        <>
                          <div style={{ textAlign: "right" }}>
                            <div style={{ fontSize: 10.5, color: t.textMuted }}>% ideal</div>
                            <div className="mono" style={{ fontSize: 13, fontWeight: 600, color: t.text }}>{ideal != null ? `${ideal.toFixed(1)}%` : "—"}</div>
                          </div>
                          <div style={{ textAlign: "right", minWidth: 86 }}>
                            <div style={{ fontSize: 10.5, color: t.textMuted }}>Diferença</div>
                            <div className="mono" style={{ fontSize: 13, fontWeight: 700, color: corDif }} title={dif == null ? "Defina a meta em Metas de alocação" : Math.abs(dif) < 0.5 ? "No alvo" : dif > 0 ? "Acima do ideal" : "Abaixo do ideal"}>
                              {dif == null ? "—" : `${dif > 0 ? "+" : dif < 0 ? "−" : ""}${Math.abs(dif).toFixed(1)}%`}
                            </div>
                            {dif != null && (() => {
                              // Em reais: quanto a classe tem a mais (+) ou a menos (−) que o ideal na carteira atual
                              const difReais = g.valorTotal - (ideal / 100) * totalCarteira;
                              return (
                                <div className="mono" style={{ fontSize: 11, fontWeight: 600, color: corDif, opacity: 0.85, marginTop: 1 }}>
                                  {`${difReais > 0.005 ? "+" : difReais < -0.005 ? "−" : ""}${fmtBRL(Math.abs(difReais))}`}
                                </div>
                              );
                            })()}
                          </div>
                        </>
                      );
                    })()}
                  </div>
                  <ChevronRight size={16} style={{ transform: expandida ? "rotate(90deg)" : "none", transition: "transform .15s", flexShrink: 0, color: t.textMuted }} />
                </button>
                {expandida && (
                  <div style={{ borderTop: `1px solid ${t.border}` }}>
                    {g.ativos.map((ativo) => {
                      const saldo = saldoAtivo(ativo);
                      const variacao = variacaoAtivo(ativo);
                      return (
                        <button key={ativo.id} onClick={() => setAtivoAbertoId(ativo.id)} style={{ width: "100%", display: "flex", alignItems: "center", gap: 10, padding: "12px 16px", background: "none", border: "none", borderBottom: `1px solid ${t.border}`, cursor: "pointer", textAlign: "left", opacity: ativo.status === "inativo" ? 0.55 : 1 }}>
                          <div style={{ width: 30, height: 30, borderRadius: 8, overflow: "hidden", background: t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, border: `1px solid ${t.border}` }}>
                            {ativo.imagem ? <img src={ativo.imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : <Icone size={14} color={t.textMuted} />}
                          </div>
                          <div style={{ minWidth: 0, flex: 1 }}>
                            <div style={{ fontWeight: 600, fontSize: 12.5, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", color: t.text }}>{ativo.nome}</div>
                            <div style={{ fontSize: 10.5, color: t.textMuted }}>{ativo.instituicaoFinanceira || "—"}</div>
                          </div>
                          <div style={{ textAlign: "right" }}>
                            <div className="mono" style={{ fontSize: 12.5, fontWeight: 600, color: t.text }}>{fmtBRL(saldo)}</div>
                            <div style={{ fontSize: 10, fontWeight: 600, color: variacao == null ? t.textMuted : (variacao >= 0 ? t.primary : t.danger) }}>
                              {variacao == null ? "—" : `${variacao >= 0 ? "+" : ""}${variacao.toFixed(2)}%`}
                            </div>
                          </div>
                        </button>
                      );
                    })}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1.2fr", gap: 14 }}>
        <ChartCard t={t} title="Investimentos por Instituição Financeira" subtitle="Distribuição do saldo atual">
          {dadosInstituicao.length === 0 ? <EmptyChart t={t} /> : (
            <>
              <ResponsiveContainer width="100%" height={220}>
                <PieChart>
                  <Pie
                    data={dadosInstituicao} dataKey="value" nameKey="name" innerRadius={55} outerRadius={85} paddingAngle={3} isAnimationActive={false}
                    label={({ cx, cy, midAngle, innerRadius, outerRadius, percent }) => {
                      const RADIAN = Math.PI / 180;
                      const raio = innerRadius + (outerRadius - innerRadius) * 0.6;
                      const x = cx + raio * Math.cos(-midAngle * RADIAN);
                      const y = cy + raio * Math.sin(-midAngle * RADIAN);
                      return (
                        <text x={x} y={y} fill="#fff" fontSize={11} fontWeight={700} textAnchor="middle" dominantBaseline="central">
                          {(percent * 100).toFixed(1)}%
                        </text>
                      );
                    }}
                    labelLine={false}
                  >
                    {dadosInstituicao.map((d, i) => <Cell key={i} fill={d.color} />)}
                  </Pie>
                  <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                </PieChart>
              </ResponsiveContainer>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 10, justifyContent: "center", marginTop: 4 }}>
                {dadosInstituicao.map((d) => (
                  <span key={d.name} style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 11.5 }}>
                    <span style={{ width: 9, height: 9, borderRadius: "50%", background: d.color }} /> {d.name}
                  </span>
                ))}
              </div>
            </>
          )}
        </ChartCard>

        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, display: "flex", flexDirection: "column" }}>
          <SectionTitle t={t} title="Investimentos por Emissor" icon={TrendingUp} />
          {ativos.length === 0 ? <EmptyState t={t} text="Nenhum ativo cadastrado ainda." /> : (() => {
            const LIMITE_EMISSORES = 6;
            const emissoresOrdenados = ativos.slice().sort((a, b) => totalAportadoAtivo(b) - totalAportadoAtivo(a));
            const emissoresExibidos = verTodosEmissores ? emissoresOrdenados : emissoresOrdenados.slice(0, LIMITE_EMISSORES);
            return (
              <>
                <div style={{ overflowX: "auto", overflowY: verTodosEmissores ? "auto" : "visible", maxHeight: verTodosEmissores ? 320 : "none" }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                    <thead>
                      <tr style={{ background: t.primary, color: "#fff" }}>
                        <th style={{ padding: "8px 10px", textAlign: "left", borderRadius: "8px 0 0 8px", fontWeight: 600 }}>Emissor</th>
                        <th style={{ padding: "8px 10px", textAlign: "right", fontWeight: 600 }}>Total Investido</th>
                        <th style={{ padding: "8px 10px", textAlign: "right", fontWeight: 600 }}>Total Resgatado</th>
                        <th style={{ padding: "8px 10px", textAlign: "right", borderRadius: "0 8px 8px 0", fontWeight: 600 }}>Últ. Atualização</th>
                      </tr>
                    </thead>
                    <tbody>
                      {emissoresExibidos.map((a) => {
                        const ultima = ultimaAtualizacaoAtivo(a);
                        return (
                          <tr key={a.id}>
                            <td style={{ ...tdStyle(t), padding: "8px 10px" }}>{a.nome}</td>
                            <td className="mono" style={{ ...tdStyle(t), padding: "8px 10px", textAlign: "right" }}>{fmtBRL(totalAportadoAtivo(a))}</td>
                            <td className="mono" style={{ ...tdStyle(t), padding: "8px 10px", textAlign: "right" }}>{fmtBRL(totalResgatadoAtivo(a))}</td>
                            <td className="mono" style={{ ...tdStyle(t), padding: "8px 10px", textAlign: "right", color: t.textMuted }}>{ultima ? dataBR(ultima) : "—"}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
                {emissoresOrdenados.length > LIMITE_EMISSORES && (
                  <button onClick={() => setVerTodosEmissores(!verTodosEmissores)} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12, fontWeight: 600, marginTop: 10, cursor: "pointer", padding: 0 }}>
                    {verTodosEmissores ? "Exibir menos" : `Exibir mais (${emissoresOrdenados.length - LIMITE_EMISSORES})`}
                    <ChevronRight size={13} style={{ transform: verTodosEmissores ? "rotate(-90deg)" : "rotate(90deg)", transition: "transform .15s" }} />
                  </button>
                )}
              </>
            );
          })()}
          <p style={{ fontSize: 10.5, color: t.textMuted, marginTop: 10 }}>"Total Investido/Resgatado" reflete os aportes e resgates registrados na tela de cada ativo — sem isso, fica em R$ 0,00.</p>
        </div>
      </div>

      {modal && <ModalAtivo t={t} dado={modal.dado} ativosExistentes={ativos} onClose={() => setModal(null)} onSave={salvarAtivo} />}
    </div>
  );
});


function AtivoDetalhe({ t, ativo, permiteDeletar, onVoltar, onRegistrarSaldo, onRegistrarMovimento, onExcluirRegistroSaldo, onExcluirMovimento, onEditar, onAlternarStatus, onExcluir }) {
  const [centavos, setCentavos] = useState(0);
  const [data, setData] = useState(fimMesReferenciaISO());
  const [tipoMov, setTipoMov] = useState("aporte");
  const [centavosMov, setCentavosMov] = useState(0);
  const [dataMov, setDataMov] = useState(hojeISO());
  const [confirmandoExclusao, setConfirmandoExclusao] = useState(false);
  const [excluindoMovimento, setExcluindoMovimento] = useState(null);
  const [excluindoRegistro, setExcluindoRegistro] = useState(null);

  const estimativa = estimativaSaldoAtivo(ativo, hojeISO());
  const saldo = estimativa.saldo;
  const variacao = variacaoAtivo(ativo);
  const historico = registrosOrdenados(ativo).slice().reverse();
  const movimentos = [...(ativo.movimentos || [])].sort((a, b) => (b.data || "").localeCompare(a.data || ""));

  const registrar = () => {
    const valor = centavos / 100;
    if (valor <= 0 || !data) return;
    onRegistrarSaldo({ data, saldo: valor });
    setCentavos(0);
  };

  const registrarMov = () => {
    const valor = centavosMov / 100;
    if (valor <= 0 || !dataMov) return;
    onRegistrarMovimento({ tipo: tipoMov, valor, data: dataMov });
    setCentavosMov(0);
  };

  const dadosGrafico = registrosOrdenados(ativo).map((r) => ({ data: dataBR(r.data), saldo: Number(r.saldo) || 0 }));

  return (
    <div>
      <button onClick={onVoltar} style={{ display: "flex", alignItems: "center", gap: 6, background: "none", border: "none", color: t.primary, fontSize: 13, fontWeight: 600, marginBottom: 14 }}>
        <ChevronLeft size={16} /> Voltar para investimentos
      </button>

      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, overflow: "hidden", boxShadow: t.shadow, marginBottom: 16 }}>
        <div style={{ height: 130, background: ativo.imagem ? `url(${ativo.imagem}) center/cover no-repeat` : t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center", position: "relative" }}>
          {!ativo.imagem && <TrendingUp size={32} color={t.textMuted} />}
          <div style={{ position: "absolute", top: 12, right: 12, display: "flex", gap: 8 }}>
            <IconBtn t={t} title="Editar" onClick={onEditar}><Pencil size={14} /></IconBtn>
            <IconBtn t={t} title={ativo.status === "ativo" ? "Inativar" : "Ativar"} onClick={onAlternarStatus}><Power size={14} /></IconBtn>
            <IconBtn t={t} title="Excluir" danger onClick={() => setConfirmandoExclusao(true)}><Trash2 size={14} /></IconBtn>
          </div>
        </div>
        {confirmandoExclusao && (
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, background: `${t.danger}15`, borderBottom: `1px solid ${t.danger}40`, padding: "10px 20px", flexWrap: "wrap" }}>
            <span style={{ fontSize: 12.5, color: t.danger }}>Excluir "{ativo.nome}" de vez? Todo o histórico de saldos e aportes dele também será apagado. Não dá pra desfazer.</span>
            <div style={{ display: "flex", gap: 8 }}>
              <button onClick={() => setConfirmandoExclusao(false)} style={btnGhost(t)}>Cancelar</button>
              <button onClick={onExcluir} style={{ ...btnPrimary(t), background: t.danger }}><Trash2 size={13} /> Excluir de vez</button>
            </div>
          </div>
        )}
        <div style={{ padding: 20 }}>
          <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 2 }}>{ativo.nome} {ativo.status === "inativo" && <span style={{ fontSize: 11, color: t.textMuted, fontWeight: 500 }}>(inativo)</span>}</div>
          <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 14 }}>{ativo.tipo}</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: 14 }}>
            <MiniStat t={t} label={estimativa.estimado ? "Saldo atual (estimado)" : "Saldo atual"} valor={fmtBRL(saldo)} />
            <MiniStat t={t} label="Variação (última atualização)" valor={variacao == null ? "—" : `${variacao >= 0 ? "+" : ""}${variacao.toFixed(2)}%`} destaque={variacao != null && variacao >= 0} />
          </div>
          {estimativa.estimado && (
            <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 10 }}>
              {estimativa.dataRegistro ? `Último saldo registrado em ${dataBR(estimativa.dataRegistro)}` : "Sem saldo registrado ainda"} {estimativa.fluxo >= 0 ? "+" : "−"} {fmtBRL(Math.abs(estimativa.fluxo))} em {estimativa.fluxo >= 0 ? "aportes" : "resgates"} lançados depois. Registre o saldo real no fim do mês para substituir a estimativa.
            </div>
          )}
        </div>
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1fr 1.3fr", gap: 16, marginBottom: 16 }}>
        <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
            <SectionTitle t={t} title="Atualizar saldo do mês" icon={Wallet} />
            <Field label="Saldo atual do ativo" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
              <CurrencyInput t={t} centavos={centavos} onChange={setCentavos} />
            </Field>
            <Field label="Data de referência" t={t} icon={<Calendar size={14} />}>
              <input type="date" value={data} onChange={(e) => setData(e.target.value)} style={inputStyle(t)} />
            </Field>
            <p style={{ fontSize: 11, color: t.textMuted, margin: "6px 0 14px" }}>Registre o saldo total do ativo nessa data — a variação % é calculada automaticamente frente ao último registro.</p>
            <button disabled={centavos <= 0} onClick={registrar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: centavos > 0 ? 1 : 0.6 }}>
              <Check size={15} /> Registrar saldo
            </button>
          </div>

          <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
            <SectionTitle t={t} title="Registrar Aporte ou Resgate" icon={ArrowLeftRight} />
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 12 }}>
              {["aporte", "resgate"].map((op) => (
                <button key={op} onClick={() => setTipoMov(op)} style={{ padding: "9px 0", borderRadius: 9, border: `1px solid ${tipoMov === op ? t.primary : t.border}`, background: tipoMov === op ? `${t.primary}18` : "transparent", color: tipoMov === op ? t.primary : t.text, fontWeight: 600, fontSize: 13, textTransform: "capitalize" }}>
                  {op}
                </button>
              ))}
            </div>
            <Field label="Valor" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
              <CurrencyInput t={t} centavos={centavosMov} onChange={setCentavosMov} />
            </Field>
            <Field label="Data" t={t} icon={<Calendar size={14} />}>
              <input type="date" value={dataMov} onChange={(e) => setDataMov(e.target.value)} style={inputStyle(t)} />
            </Field>
            <p style={{ fontSize: 11, color: t.textMuted, margin: "6px 0 14px" }}>Use isso para registrar dinheiro novo entrando ou saindo do ativo — é o que alimenta o Total Investido/Resgatado por Emissor.</p>
            <button disabled={centavosMov <= 0} onClick={registrarMov} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: centavosMov > 0 ? 1 : 0.6 }}>
              <Check size={15} /> Registrar {tipoMov}
            </button>

            {movimentos.length > 0 && (
              <div style={{ marginTop: 16 }}>
                <div style={{ fontSize: 12, fontWeight: 600, color: t.textMuted, marginBottom: 8 }}>Histórico de aportes e resgates</div>
                <div style={{ display: "flex", flexDirection: "column", maxHeight: 180, overflowY: "auto" }}>
                  {movimentos.map((m) => (
                    <div key={m.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "7px 0", borderBottom: `1px solid ${t.border}`, fontSize: 12.5, gap: 8 }}>
                      <span style={{ display: "flex", alignItems: "center", gap: 6 }}>
                        {m.tipo === "aporte" ? <ArrowUpCircle size={13} color={t.primary} /> : <ArrowDownCircle size={13} color={t.danger} />}
                        <span className="mono" style={{ color: t.textMuted }}>{dataBR(m.data)}</span>
                      </span>
                      <span style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        <span className="mono" style={{ fontWeight: 600, color: m.tipo === "aporte" ? t.primary : t.danger }}>
                          {m.tipo === "aporte" ? "+" : "−"} {fmtBRL(m.valor)}
                        </span>
                        {permiteDeletar && (
                          <button title="Excluir de vez" onClick={() => setExcluindoMovimento(m)} style={{ background: "none", border: "none", color: t.danger, display: "flex", padding: 6 }}>
                            <Trash2 size={12} />
                          </button>
                        )}
                      </span>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        </div>

        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
          <SectionTitle t={t} title="Evolução" icon={LineChartIcon} />
          {dadosGrafico.length < 2 ? (
            <EmptyState t={t} text="Registre pelo menos duas atualizações de saldo para ver a evolução no gráfico." />
          ) : (
            <ResponsiveContainer width="100%" height={180}>
              <LineChart data={dadosGrafico}>
                <CartesianGrid stroke={t.border} vertical={false} />
                <XAxis dataKey="data" tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={{ stroke: t.border }} tickLine={false} />
                <YAxis tick={{ fill: t.textMuted, fontSize: 10 }} axisLine={false} tickLine={false} />
                <Tooltip contentStyle={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }} itemStyle={{ color: t.text }} labelStyle={{ color: t.text }} formatter={(v) => fmtBRL(v)} />
                <Line type="monotone" dataKey="saldo" stroke={t.primary} strokeWidth={2} dot={{ r: 3 }} isAnimationActive={false} />
              </LineChart>
            </ResponsiveContainer>
          )}

          <div style={{ marginTop: 14 }}>
            <div style={{ fontSize: 12, fontWeight: 600, color: t.textMuted, marginBottom: 8 }}>Histórico de registros</div>
            {historico.length === 0 ? <div style={{ fontSize: 12, color: t.textMuted }}>Nenhum registro ainda.</div> : (
              <div style={{ display: "flex", flexDirection: "column", maxHeight: 200, overflowY: "auto" }}>
                {historico.map((r) => (
                  <div key={r.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "8px 0", borderBottom: `1px solid ${t.border}`, fontSize: 12.5, gap: 8 }}>
                    <span className="mono" style={{ color: t.textMuted }}>{dataBR(r.data)}</span>
                    <span style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      <span className="mono" style={{ fontWeight: 600 }}>{fmtBRL(r.saldo)}</span>
                      {permiteDeletar && (
                        <button title="Excluir de vez" onClick={() => setExcluindoRegistro(r)} style={{ background: "none", border: "none", color: t.danger, display: "flex", padding: 6 }}>
                          <Trash2 size={12} />
                        </button>
                      )}
                    </span>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      </div>
      {excluindoMovimento && (
        <ModalConfirmarExclusao t={t} titulo={excluindoMovimento.tipo === "aporte" ? "Excluir Aporte" : "Excluir Resgate"}
          mensagem={`Excluir esse ${excluindoMovimento.tipo} de ${fmtBRL(excluindoMovimento.valor)} de vez?`}
          onClose={() => setExcluindoMovimento(null)}
          onConfirmar={() => { onExcluirMovimento(excluindoMovimento); setExcluindoMovimento(null); }}
        />
      )}
      {excluindoRegistro && (
        <ModalConfirmarExclusao t={t} titulo="Excluir Registro de Saldo"
          mensagem={`Excluir o registro de saldo de ${dataBR(excluindoRegistro.data)} (${fmtBRL(excluindoRegistro.saldo)}) de vez?`}
          onClose={() => setExcluindoRegistro(null)}
          onConfirmar={() => { onExcluirRegistroSaldo(excluindoRegistro); setExcluindoRegistro(null); }}
        />
      )}
    </div>
  );
}

function ModalAtivo({ t, dado, ativosExistentes, onClose, onSave }) {
  const [nome, setNome] = useState(dado?.nome || "");
  const [tipo, setTipo] = useState(dado?.tipo || TIPOS_ATIVO[0]);
  const [instituicaoFinanceira, setInstituicaoFinanceira] = useState(dado?.instituicaoFinanceira || "");
  const [ticker, setTicker] = useState(dado?.ticker || "");
  const [coinGeckoId, setCoinGeckoId] = useState(dado?.coinGeckoId || "");
  const [imagem, setImagem] = useState(dado?.imagem || null);
  const [erroImg, setErroImg] = useState("");

  // Sugestões baseadas em ativos já cadastrados antes, para preencher mais rápido (evita digitar/errar o mesmo nome de novo)
  const nomesSugeridos = (ativosExistentes || []).map((a) => a.nome);
  const instituicoesSugeridas = (ativosExistentes || []).map((a) => a.instituicaoFinanceira);
  const temCotacaoBrapi = CLASSES_COM_TICKER_BRAPI.includes(tipo);
  const temCotacaoCripto = CLASSES_COM_ID_COINGECKO.includes(tipo);

  const escolherImagem = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErroImg("");
    if (!file.type.startsWith("image/")) { setErroImg("Selecione um arquivo de imagem."); return; }
    try {
      const dataUrl = await fileToCompressedDataURL(file, 200);
      setImagem(dataUrl);
    } catch (err) {
      setErroImg("Não foi possível carregar essa imagem.");
    }
  };

  const salvar = () => onSave({
    id: dado?.id, nome: nome.trim(), tipo, instituicaoFinanceira: instituicaoFinanceira.trim(), imagem,
    ticker: temCotacaoBrapi ? ticker.trim().toUpperCase() : "",
    coinGeckoId: temCotacaoCripto ? coinGeckoId.trim().toLowerCase() : ""
  });

  return (
    <ModalShell t={t} title={dado ? "Editar Ativo" : "Novo Ativo"} onClose={onClose}>
      <label style={{ display: "block", cursor: "pointer", marginBottom: 14 }}>
        <div style={{ height: 90, borderRadius: 12, overflow: "hidden", background: t.surfaceAlt, border: `1.5px dashed ${t.border}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
          {imagem ? <img src={imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : (
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 6, color: t.textMuted }}>
              <ImagePlus size={20} /><span style={{ fontSize: 11 }}>Adicionar imagem (opcional)</span>
            </div>
          )}
        </div>
        <input type="file" accept="image/*" onChange={escolherImagem} style={{ display: "none" }} />
      </label>
      {erroImg && <div style={{ color: t.danger, fontSize: 12, marginBottom: 10 }}>{erroImg}</div>}

      <Field label="Nome do ativo" t={t} icon={<TrendingUp size={14} />}>
        <InputComSugestoes t={t} value={nome} onChange={setNome} sugestoes={nomesSugeridos} placeholder="EX: TESOURO SELIC 2029, PETR4, BITCOIN…" />
      </Field>

      <Field label="Instituição financeira" t={t} icon={<Landmark size={14} />}>
        <InputComSugestoes t={t} value={instituicaoFinanceira} onChange={setInstituicaoFinanceira} sugestoes={instituicoesSugeridas} placeholder="EX: NUBANK, RICO, BANCO INTER…" />
      </Field>

      <div style={{ margin: "12px 0" }}>
        <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 8 }}>Tipo</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
          {TIPOS_ATIVO.map((op) => (
            <button key={op} onClick={() => setTipo(op)} style={{ padding: "8px 0", borderRadius: 9, border: `1px solid ${tipo === op ? t.primary : t.border}`, background: tipo === op ? `${t.primary}18` : "transparent", color: tipo === op ? t.primary : t.text, fontWeight: 600, fontSize: 12 }}>
              {op}
            </button>
          ))}
        </div>
      </div>

      {temCotacaoBrapi && (
        <Field label="Ticker (código na bolsa)" t={t} icon={<RefreshCw size={14} />}>
          <input value={ticker} onChange={(e) => setTicker(e.target.value.toUpperCase())} style={{ ...inputStyle(t), textTransform: "uppercase" }} placeholder="EX: PETR4, MXRF11…" />
        </Field>
      )}
      {temCotacaoBrapi && (
        <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px" }}>Opcional — preenchendo, esse ativo entra na "Sugestão de Aportes" com cotação do dia atualizada automaticamente.</p>
      )}
      {temCotacaoCripto && (
        <Field label="ID na CoinGecko" t={t} icon={<RefreshCw size={14} />}>
          <input value={coinGeckoId} onChange={(e) => setCoinGeckoId(e.target.value.toLowerCase())} style={inputStyle(t)} placeholder="EX: bitcoin, ethereum, solana…" />
        </Field>
      )}
      {temCotacaoCripto && (
        <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px" }}>Opcional — é o identificador usado pela CoinGecko (não é a sigla). Veja em coingecko.com na página da moeda.</p>
      )}

      <button disabled={!nome.trim()} onClick={salvar} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", marginTop: 8, opacity: nome.trim() ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
      {dado && <p style={{ fontSize: 11, color: t.textMuted, textAlign: "center", marginTop: 10 }}>Para excluir este ativo definitivamente, use o botão de lixeira na tela de detalhes.</p>}
    </ModalShell>
  );
}

/* ============================================================
   CARTÕES DE CRÉDITO
   ============================================================ */
const CartoesView = React.memo(function CartoesView({ t, db, onChange }) {
  const [modal, setModal] = useState(null); // {} novo | {dado} editar
  const [cartaoAbertoId, setCartaoAbertoId] = useState(null);
  const [modalBaixa, setModalBaixa] = useState(null);
  const [anoUso, setAnoUso] = useState(new Date().getFullYear()); // número ou "todos"
  const [mesUso, setMesUso] = useState(new Date().getMonth()); // 0-11 ou "todos"

  const cartoes = db.cartoes || [];
  const cartaoAberto = cartoes.find((c) => c.id === cartaoAbertoId);

  const salvarCartao = (dados) => {
    let next = { ...db };
    if (dados.id) {
      next.cartoes = (next.cartoes || []).map((c) => c.id === dados.id ? { ...c, ...dados } : c);
      onChange(next, { tipoOperacao: "edição", entidade: "Cartão", entidadeId: dados.id, detalhe: dados.nome });
    } else {
      const novo = { ...dados, id: uid(), status: "ativo" };
      next.cartoes = [...(next.cartoes || []), novo];
      onChange(next, { tipoOperacao: "criação", entidade: "Cartão", entidadeId: novo.id, detalhe: novo.nome });
    }
    setModal(null);
  };

  const alternarStatusCartao = (cartao) => {
    const novoStatus = cartao.status === "ativo" ? "inativo" : "ativo";
    const next = { ...db, cartoes: (db.cartoes || []).map((c) => c.id === cartao.id ? { ...c, status: novoStatus } : c) };
    onChange(next, { tipoOperacao: "edição", entidade: "Cartão", entidadeId: cartao.id, detalhe: `${cartao.nome} → ${novoStatus}` });
  };

  const confirmarPagamento = ({ idsSelecionados, contaPagamentoId, dataBaixa, estorno }) => {
    const idsSet = new Set(idsSelecionados);
    const selecionadas = db.transacoes.filter((x) => idsSet.has(x.id));
    const totalValor = selecionadas.reduce((s, x) => s + (Number(x.valor) || 0), 0);
    const contaNome = db.contas.find((c) => c.id === contaPagamentoId)?.nomeConta || "";

    const debito = montarDebitoPagamentoFatura({ transacoesQuitadas: selecionadas, contaPagamentoId, dataBaixa, categorias: db.categorias, estorno });

    const next = {
      ...db,
      categorias: debito ? debito.categorias : db.categorias,
      transacoes: [
        ...db.transacoes.map((x) => {
          if (!idsSet.has(x.id)) return x;
          const marcada = { ...x, status: "concluido", dataBaixa, contaPagamentoId };
          if (debito && debito.idsQuitadosCartao.includes(x.id)) marcada.grupoPagamentoFatura = debito.grupoId;
          return marcada;
        }),
        ...(debito ? [debito.tx] : [])
      ]
    };
    onChange(next, { tipoOperacao: "edição", entidade: "Fatura Paga", entidadeId: uid(), detalhe: `${selecionadas.length} despesa(s) — ${fmtBRL(totalValor)} via ${contaNome}${debito?.tx?.estornoValor ? ` (estorno de ${fmtBRL(debito.tx.estornoValor)}${debito.tx.estornoDescricao ? `: ${debito.tx.estornoDescricao}` : ""} — debitado ${fmtBRL(debito.tx.valor)})` : ""}` });
    setModalBaixa(null);
  };

  if (cartaoAberto) {
    return (
      <>
        <CartaoDetalhe
          t={t} db={db} cartao={cartaoAberto}
          onVoltar={() => setCartaoAbertoId(null)}
          onEditar={() => setModal({ dado: cartaoAberto })}
          onAlternarStatus={() => alternarStatusCartao(cartaoAberto)}
          onPagarFatura={() => setModalBaixa({ origemInicial: `cartao:${cartaoAberto.id}`, contaPadraoInicial: cartaoAberto.contaPadraoId || "" })}
        />
        {modal && <ModalCartao t={t} db={db} dado={modal.dado} onClose={() => setModal(null)} onSave={salvarCartao} />}
        {modalBaixa && <ModalBaixaLote t={t} db={db} origemInicial={modalBaixa.origemInicial} contaPadraoInicial={modalBaixa.contaPadraoInicial} onClose={() => setModalBaixa(null)} onConfirmar={confirmarPagamento} />}
      </>
    );
  }

  const cartoesAtivos = cartoes.filter((c) => c.status !== "inativo");
  const totalFaturasAbertas = cartoesAtivos.reduce((s, c) => s + faturaAbertaCartao(c, db.transacoes), 0);

  /* ---------- Uso dos cartões no período (ano/mês): total lançado, já pago e a pagar. Despesas canceladas não contam. ---------- */
  const anosUso = Array.from(new Set([
    new Date().getFullYear(),
    ...(db.transacoes || []).filter((x) => x.tipo === "Despesa" && x.origemTipo === "cartao" && x.data).map((x) => Number(x.data.slice(0, 4)))
  ])).sort((a, b) => a - b);
  const prefixoUso = anoUso === "todos" ? "" : (mesUso === "todos" ? `${anoUso}-` : `${anoUso}-${String(Number(mesUso) + 1).padStart(2, "0")}`);
  const rotuloPeriodoUso = anoUso === "todos" ? (mesUso === "todos" ? "todo o período" : `${MESES_LONGOS[mesUso]} de todos os anos`) : (mesUso === "todos" ? `ano de ${anoUso}` : `${MESES_LONGOS[mesUso]} de ${anoUso}`);
  const usoCartao = (c) => {
    const lista = despesasCartao(c, db.transacoes).filter((x) => x.status !== "cancelado" && (x.data || "").startsWith(prefixoUso) && (anoUso !== "todos" || mesUso === "todos" || Number((x.data || "").slice(5, 7)) === Number(mesUso) + 1));
    const pago = lista.filter((x) => x.status === "concluido").reduce((s, x) => s + (Number(x.valor) || 0), 0);
    const aPagar = lista.filter((x) => x.status !== "concluido").reduce((s, x) => s + (Number(x.valor) || 0), 0);
    return { qtd: lista.length, total: pago + aPagar, pago, aPagar };
  };
  const dadosUso = cartoesAtivos.map((c) => { const u = usoCartao(c); return { nome: c.nome.length > 16 ? `${c.nome.slice(0, 15)}…` : c.nome, pago: Math.round(u.pago * 100) / 100, aPagar: Math.round(u.aPagar * 100) / 100, total: u.total }; })
    .sort((a, b) => b.total - a.total);
  const totalUsoPeriodo = dadosUso.reduce((s, d) => s + d.total, 0);
  const totalPagoPeriodo = dadosUso.reduce((s, d) => s + d.pago, 0);

  return (
    <div>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16, flexWrap: "wrap", gap: 10 }}>
        <div>
          <div style={{ fontSize: 12.5, color: t.textMuted }}>Total das faturas em aberto</div>
          <div className="mono" style={{ fontSize: 22, fontWeight: 600 }}>{fmtBRL(totalFaturasAbertas)}</div>
        </div>
        <button onClick={() => setModal({})} style={btnPrimary(t)}><Plus size={15} /> Novo Cartão</button>
      </div>

      {cartoes.length === 0 ? (
        <EmptyState t={t} text="Nenhum cartão cadastrado ainda. Clique em “Novo Cartão” para começar." />
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(250px, 1fr))", gap: 14 }}>
          {cartoes.map((c) => {
            const fatura = faturaAbertaCartao(c, db.transacoes);
            const limite = Number(c.limite) || 0;
            const pctUso = limite > 0 ? Math.min(100, Math.round((fatura / limite) * 100)) : 0;
            const disponivel = limite > 0 ? Math.max(0, limite - fatura) : null;
            const fechamento = proximaDataDoMes(c.diaFechamento);
            const vencimento = proximaDataDoMes(c.diaVencimento);
            const proximasFaturas = totalParcelasFuturasCartao(c, db.transacoes);
            const uso = usoCartao(c);
            const pctPago = uso.total > 0 ? Math.round((uso.pago / uso.total) * 100) : 0;
            return (
              <div key={c.id} style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 16, boxShadow: t.shadow, opacity: c.status === "inativo" ? 0.55 : 1 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
                  <div style={{ width: 38, height: 38, borderRadius: 10, overflow: "hidden", background: t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, border: `1px solid ${t.border}` }}>
                    {c.imagem ? <img src={c.imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : <CreditCard size={16} color={t.textMuted} />}
                  </div>
                  <div style={{ minWidth: 0, flex: 1 }}>
                    <div style={{ fontWeight: 600, fontSize: 13.5, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{c.nome}</div>
                    {fechamento && <div style={{ fontSize: 11, color: t.textMuted }}>fecha em {dataBR(fechamento)}</div>}
                  </div>
                  <IconBtn t={t} title="Configurações" onClick={() => setCartaoAbertoId(c.id)}><Settings size={14} /></IconBtn>
                </div>
                <div className="mono" style={{ fontSize: 19, fontWeight: 600, marginBottom: 4 }}>{fmtBRL(fatura)}</div>
                <div style={{ fontSize: 11, color: t.textMuted, marginBottom: 10 }}>fatura em aberto</div>
                {limite > 0 && (
                  <>
                    <div style={{ height: 7, borderRadius: 5, background: t.surfaceAlt, overflow: "hidden", marginBottom: 6 }}>
                      <div style={{ height: "100%", width: `${pctUso}%`, background: pctUso >= 90 ? t.danger : t.primary, borderRadius: 5 }} />
                    </div>
                    <div style={{ fontSize: 11, color: t.textMuted, marginBottom: 8 }}>{pctUso}% do limite · disponível {fmtBRL(disponivel)}</div>
                  </>
                )}
                {vencimento && <div style={{ fontSize: 11, color: t.textMuted }}>vencimento {dataBR(vencimento)}</div>}
                {proximasFaturas > 0 && (
                  <div style={{ fontSize: 11, color: t.accent, marginTop: 6, paddingTop: 6, borderTop: `1px dashed ${t.border}` }}>
                    + {fmtBRL(proximasFaturas)} já lançado para faturas futuras
                  </div>
                )}
                <div style={{ marginTop: 10, paddingTop: 10, borderTop: `1px solid ${t.border}` }}>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: t.textMuted, marginBottom: 5 }}>
                    <span>Lançadas no período</span>
                    <span className="mono" style={{ fontWeight: 700, color: t.text }}>{fmtBRL(uso.total)}</span>
                  </div>
                  <div title={`${pctPago}% pago`} style={{ display: "flex", height: 8, borderRadius: 5, background: t.surfaceAlt, overflow: "hidden" }}>
                    <div style={{ width: `${uso.total > 0 ? (uso.pago / uso.total) * 100 : 0}%`, background: t.primary }} />
                    <div style={{ width: `${uso.total > 0 ? (uso.aPagar / uso.total) * 100 : 0}%`, background: t.accent }} />
                  </div>
                  <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, marginTop: 5 }}>
                    <span style={{ color: t.primary }}>Pago {fmtBRL(uso.pago)}</span>
                    <span style={{ color: t.accent }}>Falta {fmtBRL(uso.aPagar)}</span>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {cartoesAtivos.length > 0 && (
        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginTop: 14 }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 6 }}>
            <SectionTitle t={t} title="Uso dos cartões no período" icon={CreditCard} />
            <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
              <select aria-label="Mês" value={mesUso} onChange={(e) => setMesUso(e.target.value === "todos" ? "todos" : Number(e.target.value))} style={{ ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12.5, flex: "none", width: "auto" }}>
                <option value="todos">Todos os meses</option>
                {MESES_LONGOS.map((m, i) => <option key={m} value={i}>{m}</option>)}
              </select>
              <select aria-label="Ano" value={anoUso} onChange={(e) => setAnoUso(e.target.value === "todos" ? "todos" : Number(e.target.value))} style={{ ...selectStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "6px 8px", fontSize: 12.5, flex: "none", width: "auto" }}>
                <option value="todos">Todos os anos</option>
                {anosUso.map((a) => <option key={a} value={a}>{a}</option>)}
              </select>
            </div>
          </div>
          <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 10 }}>Despesas lançadas em {rotuloPeriodoUso}, por cartão (não conta as canceladas).</div>
          <div style={{ display: "flex", gap: 28, flexWrap: "wrap", marginBottom: 8 }}>
            <div><div style={{ fontSize: 11, color: t.textMuted }}>Total lançado</div><div className="mono" style={{ fontSize: 17, fontWeight: 700 }}>{fmtBRL(totalUsoPeriodo)}</div></div>
            <div><div style={{ fontSize: 11, color: t.textMuted }}>Já pago</div><div className="mono" style={{ fontSize: 17, fontWeight: 700, color: t.primary }}>{fmtBRL(totalPagoPeriodo)}</div></div>
            <div><div style={{ fontSize: 11, color: t.textMuted }}>Falta pagar</div><div className="mono" style={{ fontSize: 17, fontWeight: 700, color: t.accent }}>{fmtBRL(totalUsoPeriodo - totalPagoPeriodo)}</div></div>
          </div>
          {totalUsoPeriodo === 0 ? (
            <div style={{ fontSize: 12.5, color: t.textMuted, padding: "18px 0" }}>Nenhuma despesa de cartão lançada nesse período.</div>
          ) : (
            <div style={{ height: Math.max(120, dadosUso.length * 44 + 40) }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={dadosUso} layout="vertical" margin={{ left: 8, right: 24, top: 4, bottom: 4 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={t.border} horizontal={false} />
                  <XAxis type="number" tick={{ fontSize: 11, fill: t.textMuted }} tickFormatter={tickCompacto} />
                  <YAxis type="category" dataKey="nome" width={120} tick={{ fontSize: 11.5, fill: t.text }} />
                  <Tooltip formatter={(v, n) => [fmtBRL(v), n]} contentStyle={tooltipBox(t)} cursor={{ fill: t.surfaceAlt }} />
                  <Legend wrapperStyle={{ fontSize: 11.5 }} />
                  <Bar dataKey="pago" name="Pago" stackId="u" fill={t.primary} isAnimationActive={false} />
                  <Bar dataKey="aPagar" name="A pagar" stackId="u" fill={t.accent} radius={[0, 4, 4, 0]} isAnimationActive={false} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>
      )}

      {modal && <ModalCartao t={t} db={db} dado={modal.dado} onClose={() => setModal(null)} onSave={salvarCartao} />}
    </div>
  );
});

function CartaoDetalhe({ t, db, cartao, onVoltar, onEditar, onAlternarStatus, onPagarFatura }) {
  const fatura = faturaAbertaCartao(cartao, db.transacoes);
  const limite = Number(cartao.limite) || 0;
  const pctUso = limite > 0 ? Math.min(100, Math.round((fatura / limite) * 100)) : 0;
  const disponivel = limite > 0 ? Math.max(0, limite - fatura) : null;
  const fechamento = proximaDataDoMes(cartao.diaFechamento);
  const vencimento = proximaDataDoMes(cartao.diaVencimento);

  const lancamentosFatura = despesasFaturaAtual(cartao, db.transacoes).sort((a, b) => (a.data || "").localeCompare(b.data || ""));
  const todasPendentes = despesasCartao(cartao, db.transacoes).filter((tx) => tx.status === "pendente");
  const idsFaturaAtual = new Set(lancamentosFatura.map((tx) => tx.id));
  const parcelasFuturas = todasPendentes
    .filter((tx) => !idsFaturaAtual.has(tx.id))
    .sort((a, b) => (a.data || "").localeCompare(b.data || ""));

  const historico = faturasFechadasCartao(cartao, db.transacoes);

  return (
    <div>
      <button onClick={onVoltar} style={{ display: "flex", alignItems: "center", gap: 6, background: "none", border: "none", color: t.primary, fontSize: 13, fontWeight: 600, marginBottom: 14 }}>
        <ChevronLeft size={16} /> Voltar para cartões
      </button>

      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, overflow: "hidden", boxShadow: t.shadow, marginBottom: 16 }}>
        <div style={{ height: 120, background: cartao.imagem ? `url(${cartao.imagem}) center/cover no-repeat` : t.surfaceAlt, display: "flex", alignItems: "center", justifyContent: "center", position: "relative" }}>
          {!cartao.imagem && <CreditCard size={32} color={t.textMuted} />}
          <div style={{ position: "absolute", top: 12, right: 12, display: "flex", gap: 8 }}>
            <IconBtn t={t} title="Editar" onClick={onEditar}><Pencil size={14} /></IconBtn>
            <IconBtn t={t} title={cartao.status === "ativo" ? "Inativar" : "Ativar"} onClick={onAlternarStatus}><Power size={14} /></IconBtn>
          </div>
        </div>
        <div style={{ padding: 20 }}>
          <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 14 }}>{cartao.nome} {cartao.status === "inativo" && <span style={{ fontSize: 11, color: t.textMuted, fontWeight: 500 }}>(inativo)</span>}</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 14, marginBottom: 16 }}>
            <MiniStat t={t} label="Fatura em aberto" valor={fmtBRL(fatura)} destaque />
            <MiniStat t={t} label="Limite" valor={limite > 0 ? fmtBRL(limite) : "não informado"} />
            <MiniStat t={t} label="Disponível" valor={disponivel != null ? fmtBRL(disponivel) : "—"} />
            <MiniStat t={t} label="Fecha em" valor={fechamento ? dataBR(fechamento) : "—"} />
            <MiniStat t={t} label="Vence em" valor={vencimento ? dataBR(vencimento) : "—"} />
          </div>
          {limite > 0 && (
            <div style={{ height: 10, borderRadius: 6, background: t.surfaceAlt, overflow: "hidden", marginBottom: 14 }}>
              <div style={{ height: "100%", width: `${pctUso}%`, background: pctUso >= 90 ? t.danger : t.primary, borderRadius: 6 }} />
            </div>
          )}
          {!cartao.diaFechamento && (
            <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 10px" }}>Cadastre o dia de fechamento para separar a fatura atual de parcelas de meses futuros.</p>
          )}
          <button disabled={lancamentosFatura.length === 0} onClick={onPagarFatura} style={{ ...btnPrimary(t), opacity: lancamentosFatura.length === 0 ? 0.5 : 1 }}>
            <CheckCircle2 size={15} /> Pagar Fatura {lancamentosFatura.length > 0 ? `(${fmtBRL(fatura)})` : ""}
          </button>
        </div>
      </div>

      <div className="grid-2col" style={{ display: "grid", gridTemplateColumns: "1.2fr 1fr", gap: 16 }}>
        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
          <SectionTitle t={t} title="Lançamentos da fatura atual" icon={Receipt} />
          {lancamentosFatura.length === 0 ? (
            <EmptyState t={t} text="Nenhuma despesa pendente na fatura atual." />
          ) : (
            <div style={{ display: "flex", flexDirection: "column", maxHeight: 320, overflowY: "auto" }}>
              {lancamentosFatura.map((tx) => (
                <div key={tx.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "9px 0", borderBottom: `1px solid ${t.border}`, gap: 10 }}>
                  <span style={{ fontSize: 12.5, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tx.descricao}</span>
                  <span className="mono" style={{ fontSize: 10.5, color: t.textMuted }}>{dataBR(tx.data)}</span>
                  <span className="mono" style={{ fontSize: 13, fontWeight: 600, color: t.danger }}>{fmtBRL(tx.valor)}</span>
                </div>
              ))}
            </div>
          )}

          {parcelasFuturas.length > 0 && (
            <>
              <div style={{ marginTop: 16, marginBottom: 8, fontSize: 12, fontWeight: 600, color: t.textMuted }}>Parcelas de faturas futuras ({fmtBRL(parcelasFuturas.reduce((s, tx) => s + (Number(tx.valor) || 0), 0))})</div>
              <div style={{ display: "flex", flexDirection: "column", maxHeight: 200, overflowY: "auto", opacity: 0.7 }}>
                {parcelasFuturas.map((tx) => (
                  <div key={tx.id} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "9px 0", borderBottom: `1px solid ${t.border}`, gap: 10 }}>
                    <span style={{ fontSize: 12.5, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tx.descricao}</span>
                    <span className="mono" style={{ fontSize: 10.5, color: t.textMuted }}>{dataBR(tx.data)}</span>
                    <span className="mono" style={{ fontSize: 13, fontWeight: 600 }}>{fmtBRL(tx.valor)}</span>
                  </div>
                ))}
              </div>
            </>
          )}
        </div>

        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
          <SectionTitle t={t} title="Histórico de faturas pagas" icon={HistoryIcon} />
          {historico.length === 0 ? (
            <EmptyState t={t} text="Nenhuma fatura paga ainda." />
          ) : (
            <div style={{ display: "flex", flexDirection: "column", maxHeight: 320, overflowY: "auto" }}>
              {historico.map((h) => (
                <div key={h.mes} style={{ display: "flex", justifyContent: "space-between", padding: "9px 0", borderBottom: `1px solid ${t.border}`, fontSize: 12.5 }}>
                  <span>{MESES_LONGOS[Number(h.mes.slice(5, 7)) - 1]} de {h.mes.slice(0, 4)}</span>
                  <span className="mono" style={{ fontWeight: 600 }}>{fmtBRL(h.total)}</span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

/* ============================================================
   AUDITORIA
   ============================================================ */
/* ============================================================
   VEÍCULOS — cadastro de veículos + Ordens de Serviço (manutenção e documentos)
   Cada OS reúne vários itens (item, descrição, qtd, preço unitário, total). Ao "Lançar despesa", a OS
   vira despesa(s) em Transações — à vista ou parcelada — na conta/cartão escolhido, com o número da OS
   gravado na transação (campos osId / osNumero) pra dar pra rastrear de volta.
   ============================================================ */
const TIPOS_OS = ["Manutenção", "Acessório", "Documento"];
/* Seção/categoria de gasto a que a OS pertence */
const secaoDaOS = (o) => (o.tipo === "Documento" ? "documentos" : o.tipo === "Acessório" ? "acessorios" : "manutencao");
const SUGESTOES_ITEM_OS = {
  "Manutenção": ["Óleo do motor", "Filtro de óleo", "Filtro de ar", "Filtro de combustível", "Filtro de cabine", "Pastilha de freio", "Disco de freio", "Pneu", "Alinhamento", "Balanceamento", "Bateria", "Correia dentada", "Velas", "Amortecedor", "Mão de obra", "Lavagem"],
  "Acessório": ["Película / insulfilm", "Som automotivo", "Multimídia", "Alarme", "Câmera de ré", "Sensor de estacionamento", "Tapetes", "Capas de banco", "Suporte de celular", "Engate", "Rack / bagageiro", "Farol de milha", "Mão de obra de instalação"],
  "Documento": ["IPVA", "Licenciamento", "Seguro", "Seguro obrigatório", "Multa", "Transferência", "Vistoria", "Emplacamento", "Despachante"]
};
const CORES_VEICULO = {
  BRANCO: "#F5F5F2", PRETO: "#1B1B1B", PRATA: "#C3C6CA", CINZA: "#7D8187", VERMELHO: "#C8302E", AZUL: "#2A5BB8",
  VERDE: "#2F7D4F", AMARELO: "#E8C22F", LARANJA: "#E07A2A", MARROM: "#6E4A2F", BEGE: "#D8C7A3", VINHO: "#6D1F2E", DOURADO: "#C9A54B"
};
const corVeiculoHex = (nome) => CORES_VEICULO[normalizarNomeCategoria(nome)] || null;
const fmtNumeroOS = (n) => `OS ${String(n || 0).padStart(4, "0")}`;
const totalItemOS = (it) => Math.round((Number(it.qtd) || 0) * (Number(it.precoUnit) || 0) * 100) / 100;
const totalOS = (os) => Math.round((os.itens || []).reduce((s, it) => s + totalItemOS(it), 0) * 100) / 100;
const STATUS_OS = {
  aberta: { label: "Aberta", cor: (t) => t.accent },
  lancada: { label: "Lançada", cor: (t) => t.primary },
  registrada: { label: "Só registro", cor: () => "#7C5CC4" }, // OS sem contas a pagar (já paga / só histórico)
  cancelada: { label: "Cancelada", cor: (t) => t.textMuted }
};

/* ---------- Lembretes de manutenção por quilometragem ----------
   Cada veículo guarda seus lembretes em veiculo.lembretes = [{ id, nome, intervaloKm, antecedenciaKm, kmUltima, ativo }]
   e leituras avulsas do hodômetro em veiculo.leiturasKm = [{ id, data, km }].
   - Km atual do veículo = maior km entre as OS (não canceladas) e as leituras avulsas.
   - Última realização de um lembrete = maior km das OS (não canceladas) que marcaram esse lembrete
     (os.lembretesRealizados = [lembreteId]); se nenhuma OS marcou, usa o "km da última vez" informado no cadastro.
   - Próxima = última + intervalo. Aviso quando faltar ≤ antecedência (padrão 2.000 km); "vencida" quando passar. */
const fmtKm = (n) => `${Math.round(Number(n) || 0).toLocaleString("pt-BR")} km`;
const LEMBRETES_SUGERIDOS = [
  { nome: "Troca de óleo", intervaloKm: 10000, intervaloMeses: 12 },
  { nome: "Filtro de ar", intervaloKm: 10000, intervaloMeses: 12 },
  { nome: "Alinhamento e balanceamento", intervaloKm: 10000, intervaloMeses: 12 },
  { nome: "Pastilhas de freio", intervaloKm: 30000, intervaloMeses: 24 },
  { nome: "Correia dentada", intervaloKm: 50000, intervaloMeses: 60 },
  { nome: "Velas", intervaloKm: 40000, intervaloMeses: 48 },
  { nome: "Fluido de freio", intervaloKm: 0, intervaloMeses: 24 },
  { nome: "Bateria", intervaloKm: 0, intervaloMeses: 36 },
  { nome: "Revisão geral", intervaloKm: 10000, intervaloMeses: 12 }
];
function kmAtualVeiculo(db, veiculo) {
  const kmsOS = (db.ordensServico || []).filter((o) => o.veiculoId === veiculo.id && o.status !== "cancelada").map((o) => Number(o.km) || 0);
  const kmsLeitura = (veiculo.leiturasKm || []).map((l) => Number(l.km) || 0);
  const kmsBase = (veiculo.lembretes || []).map((l) => Number(l.kmUltima) || 0);
  const kmsAbast = (db.abastecimentos || []).filter((a) => a.veiculoId === veiculo.id).map((a) => Number(a.km) || 0);
  return Math.max(0, ...kmsOS, ...kmsLeitura, ...kmsBase, ...kmsAbast);
}
/* Leitura mais alta registrada (pra mostrar "atualizado em …") */
function ultimaLeituraVeiculo(db, veiculo) {
  const fontes = [
    ...(db.ordensServico || []).filter((o) => o.veiculoId === veiculo.id && o.status !== "cancelada" && Number(o.km) > 0).map((o) => ({ km: Number(o.km), data: o.data, origem: fmtNumeroOS(o.numero) })),
    ...(veiculo.leiturasKm || []).map((l) => ({ km: Number(l.km) || 0, data: l.data, origem: "leitura manual" })),
    ...(db.abastecimentos || []).filter((a) => a.veiculoId === veiculo.id && Number(a.km) > 0).map((a) => ({ km: Number(a.km), data: a.data, origem: "abastecimento" }))
  ];
  return fontes.sort((a, b) => b.km - a.km || (b.data || "").localeCompare(a.data || ""))[0] || null;
}
const diasEntreISO = (a, b) => { const [y1, m1, d1] = a.split("-").map(Number); const [y2, m2, d2] = b.split("-").map(Number); return Math.round((Date.UTC(y2, m2 - 1, d2) - Date.UTC(y1, m1 - 1, d1)) / 86400000); };
const ORDEM_GRAVIDADE_LEMBRETE = { "sem-referencia": 0, ok: 1, proxima: 2, vencida: 3 };
function statusLembrete(db, veiculo, lembrete, kmAtual = kmAtualVeiculo(db, veiculo), hojeIso = hojeISO()) {
  const intervalo = Number(lembrete.intervaloKm) || 0;
  const antecedencia = lembrete.antecedenciaKm === "" || lembrete.antecedenciaKm == null ? 2000 : Number(lembrete.antecedenciaKm) || 0;
  const meses = Number(lembrete.intervaloMeses) || 0;
  const antecedenciaDias = lembrete.antecedenciaDias === "" || lembrete.antecedenciaDias == null ? 30 : Number(lembrete.antecedenciaDias) || 0;
  const osMarcadas = (db.ordensServico || []).filter((o) => o.veiculoId === veiculo.id && o.status !== "cancelada" && (o.lembretesRealizados || []).includes(lembrete.id));
  // ---- por km ----
  const realizacoes = osMarcadas.filter((o) => Number(o.km) > 0).map((o) => ({ km: Number(o.km), data: o.data, os: o }));
  const ultimaOS = realizacoes.sort((a, b) => b.km - a.km)[0] || null;
  const temBase = lembrete.kmUltima !== "" && lembrete.kmUltima != null;
  const kmBase = Number(lembrete.kmUltima) || 0;
  const ultima = ultimaOS && (!temBase || ultimaOS.km >= kmBase) ? ultimaOS : (temBase ? { km: kmBase, data: null, os: null } : null);
  let stKm = null, proxima = null, faltam = null, pctKm = 0;
  if (intervalo && ultima) {
    proxima = ultima.km + intervalo; faltam = proxima - kmAtual;
    pctKm = Math.max(0, Math.min(100, ((kmAtual - ultima.km) / intervalo) * 100));
    stKm = faltam <= 0 ? "vencida" : faltam <= antecedencia ? "proxima" : "ok";
  }
  // ---- por prazo (meses) ----
  const datasOS = osMarcadas.map((o) => o.data).filter(Boolean);
  const ultimaData = [...datasOS, lembrete.dataUltima].filter(Boolean).sort().pop() || null;
  let stTempo = null, proximaData = null, faltamDias = null, pctTempo = 0;
  if (meses && ultimaData) {
    proximaData = addMonthsISO(ultimaData, meses);
    faltamDias = diasEntreISO(hojeIso, proximaData);
    const total = Math.max(1, diasEntreISO(ultimaData, proximaData));
    pctTempo = Math.max(0, Math.min(100, ((total - faltamDias) / total) * 100));
    stTempo = faltamDias <= 0 ? "vencida" : faltamDias <= antecedenciaDias ? "proxima" : "ok";
  }
  const base = { kmAtual, antecedencia, intervalo, ultima, proxima, faltam, meses, antecedenciaDias, ultimaData, proximaData, faltamDias };
  if (!stKm && !stTempo) return { ...base, status: "sem-referencia", motivo: null, pct: 0 };
  // vale o critério mais grave (o que vencer primeiro)
  const gKm = stKm ? ORDEM_GRAVIDADE_LEMBRETE[stKm] : -1, gT = stTempo ? ORDEM_GRAVIDADE_LEMBRETE[stTempo] : -1;
  const motivo = gT > gKm ? "tempo" : "km";
  return { ...base, status: motivo === "tempo" ? stTempo : stKm, motivo, pct: Math.max(pctKm, pctTempo) };
}
/* Lembretes que pedem atenção (próximos ou vencidos) nos veículos ativos — usado no banner do Dashboard */
function lembretesPendentes(db) {
  const lista = [];
  for (const v of db.veiculos || []) {
    if (v.status === "inativo") continue;
    const kmAtual = kmAtualVeiculo(db, v);
    for (const l of v.lembretes || []) {
      if (l.ativo === false) continue;
      const st = statusLembrete(db, v, l, kmAtual);
      if (st.status === "proxima" || st.status === "vencida") lista.push({ veiculo: v, lembrete: l, ...st });
    }
  }
  return lista.sort((a, b) => (ORDEM_GRAVIDADE_LEMBRETE[b.status] - ORDEM_GRAVIDADE_LEMBRETE[a.status]) || (b.pct - a.pct));
}
const corStatusLembrete = (t, status) => status === "vencida" ? t.danger : status === "proxima" ? t.accent : status === "ok" ? t.primary : t.textMuted;
const fmtPrazoDias = (d) => { const n = Math.abs(d); return n >= 60 ? `${Math.round(n / 30)} meses` : `${n} ${n === 1 ? "dia" : "dias"}`; };
const textoStatusLembrete = (st) => st.status === "sem-referencia" ? (st.meses && !st.intervalo ? "informe a data da última vez" : "informe o km da última vez")
  : st.motivo === "tempo" ? (st.status === "vencida" ? `vencida há ${fmtPrazoDias(st.faltamDias)}` : `faltam ${fmtPrazoDias(st.faltamDias)}`)
  : st.status === "vencida" ? `vencida há ${fmtKm(-st.faltam)}` : `faltam ${fmtKm(st.faltam)}`;

/* Categoria padrão para despesas de veículo: procura "Transporte", "Veículo", "Carro"… nas categorias de despesa ativas */
/* Categoria/subcategoria das despesas geradas pelas OS de um veículo:
   1) o que estiver configurado no próprio veículo (Editar veículo → "Classificação das despesas");
   2) senão, categoria "Variável" + a subcategoria de manutenção que tenha o nome do veículo
      (ex.: veículo "FORD FOCUS" → "MANUTENÇÃO FOCUS"; "PEUGEOT 307" → "MANUTENÇÃO PEUGEOT"/"PEUGEOUT" —
      compara só as 5 primeiras letras de cada palavra do nome, pra tolerar pequenas diferenças de grafia);
   3) senão, "Variável" sem subcategoria; 4) senão, Transporte/Veículo/Carro. */
function palavrasNomeVeiculo(nome) {
  return normalizarNomeCategoria(nome).split(/[^A-Z0-9]+/).filter((p) => p.length >= 3 && !/^\d+$/.test(p));
}
function sugerirClassificacaoVeiculo(db, veiculo) {
  const categoriasDespesa = (db.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo");
  const variavel = categoriasDespesa.find((c) => normalizarNomeCategoria(c.nome) === "VARIAVEL");
  if (!variavel) return { categoriaId: categoriaPadraoVeiculo(db), subcategoriaId: "" };
  const palavras = palavrasNomeVeiculo(veiculo?.nome);
  const subs = (db.subcategorias || []).filter((sc) => sc.categoriaId === variavel.id && sc.status === "ativo");
  const sub = subs.find((sc) => {
    const n = normalizarNomeCategoria(sc.nome);
    return n.includes("MANUT") && palavras.some((p) => n.includes(p.slice(0, 5)));
  });
  return { categoriaId: variavel.id, subcategoriaId: sub?.id || "" };
}
function classificacaoVeiculo(db, veiculo) {
  const cat = veiculo?.categoriaPadraoId && (db.categorias || []).find((c) => c.id === veiculo.categoriaPadraoId && c.status === "ativo");
  if (cat) {
    const sub = veiculo.subcategoriaPadraoId && (db.subcategorias || []).find((sc) => sc.id === veiculo.subcategoriaPadraoId && sc.categoriaId === cat.id && sc.status === "ativo");
    return { categoriaId: cat.id, subcategoriaId: sub?.id || "" };
  }
  return sugerirClassificacaoVeiculo(db, veiculo);
}

/* ---------- Anexos (nota fiscal em PDF, fotos do orçamento do mecânico) ----------
   Só armazenamento: os arquivos vão para o Supabase Storage (bucket privado "anexos", pasta do próprio
   usuário) e a OS guarda apenas nome/tipo/tamanho/caminho. Nada é lido ou extraído dos arquivos.
   Não vão pro JSON do financas_dados de propósito — base64 de PDF/foto deixaria cada salvamento pesado. */
const BUCKET_ANEXOS = "anexos";
const TAMANHO_MAX_ANEXO = 10 * 1024 * 1024; // 10 MB por arquivo
const nomeArquivoSeguro = (nome) => (nome || "arquivo").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-zA-Z0-9._-]+/g, "_").slice(-80);
const fmtTamanho = (b) => b >= 1024 * 1024 ? `${(b / 1024 / 1024).toFixed(1).replace(".", ",")} MB` : `${Math.max(1, Math.round(b / 1024))} KB`;
const anexosStorage = {
  disponivel: () => !!supabase,
  async enviar(file, pasta) {
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) throw new Error("Sessão expirada — entre de novo para anexar arquivos.");
    const path = `${user.id}/${pasta}/${Date.now()}-${nomeArquivoSeguro(file.name)}`;
    const { error } = await supabase.storage.from(BUCKET_ANEXOS).upload(path, file, { contentType: file.type || undefined, upsert: false });
    if (error) throw new Error(/bucket not found/i.test(error.message) ? "O armazenamento de anexos ainda não foi criado no Supabase (rode o bloco de anexos do schema.sql)." : error.message);
    return { id: uid(), nome: file.name, tipo: file.type || "", tamanho: file.size, path, enviadoEm: nowISO() };
  },
  async abrir(anexo) {
    const janela = window.open("", "_blank"); // abre já no clique (evita bloqueio de pop-up no celular)
    const { data, error } = await supabase.storage.from(BUCKET_ANEXOS).createSignedUrl(anexo.path, 60 * 10);
    if (error || !data?.signedUrl) { if (janela) janela.close(); throw new Error(error?.message || "Não foi possível abrir o arquivo."); }
    if (janela) janela.location.href = data.signedUrl; else window.location.href = data.signedUrl;
  },
  async remover(anexos) {
    const paths = (anexos || []).map((a) => a.path).filter(Boolean);
    if (paths.length) await supabase.storage.from(BUCKET_ANEXOS).remove(paths);
  }
};

function AnexosOS({ t, osId, anexos, onChange }) {
  const [enviando, setEnviando] = useState(0);
  const [erro, setErro] = useState("");
  const [removendoId, setRemovendoId] = useState(null);
  const inputRef = useRef(null);
  const disponivel = anexosStorage.disponivel();

  const escolher = async (e) => {
    const arquivos = Array.from(e.target.files || []);
    e.target.value = "";
    if (!arquivos.length) return;
    setErro("");
    const grandes = arquivos.filter((f) => f.size > TAMANHO_MAX_ANEXO);
    const validos = arquivos.filter((f) => f.size <= TAMANHO_MAX_ANEXO && (f.type === "application/pdf" || f.type.startsWith("image/") || /\.pdf$/i.test(f.name)));
    if (grandes.length) setErro(`${grandes.map((f) => f.name).join(", ")}: acima de 10 MB, não enviado.`);
    if (validos.length < arquivos.length - grandes.length) setErro((x) => `${x ? x + " " : ""}Só PDF ou imagem.`);
    setEnviando(validos.length);
    const novos = [];
    for (const f of validos) {
      try { novos.push(await anexosStorage.enviar(f, `os/${osId}`)); }
      catch (err) { setErro(err.message || "Falha ao enviar o arquivo."); }
      setEnviando((n) => n - 1);
    }
    if (novos.length) onChange([...(anexos || []), ...novos], { adicionados: novos });
  };

  const remover = async (anexo) => {
    try { await anexosStorage.remover([anexo]); } catch (err) { /* se já não existir no storage, só tira da lista */ }
    onChange((anexos || []).filter((a) => a.id !== anexo.id), { removidos: [anexo] });
    setRemovendoId(null);
  };

  const abrir = async (anexo) => {
    try { setErro(""); await anexosStorage.abrir(anexo); } catch (err) { setErro(err.message); }
  };

  return (
    <div style={{ border: `1px dashed ${t.border}`, borderRadius: 12, padding: 12, marginTop: 12 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, flexWrap: "wrap" }}>
        <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, display: "flex", alignItems: "center", gap: 6 }}>
          <Paperclip size={14} /> Nota fiscal e comprovantes {anexos?.length ? `(${anexos.length})` : ""}
        </div>
        <input ref={inputRef} type="file" accept="application/pdf,image/*" multiple onChange={escolher} style={{ display: "none" }} />
        <button type="button" disabled={!disponivel || enviando > 0} onClick={() => inputRef.current?.click()} style={{ ...btnGhost(t), opacity: disponivel ? 1 : 0.5 }}>
          {enviando > 0 ? <><Loader2 size={14} className="spin" /> Enviando…</> : <><Upload size={14} /> Anexar PDF ou imagem</>}
        </button>
      </div>
      {(!anexos || anexos.length === 0) && enviando === 0 && (
        <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 6 }}>
          {disponivel ? "Guarde aqui a nota fiscal (PDF) ou fotos do orçamento/recibo do mecânico. Até 10 MB por arquivo." : "Anexos precisam do Supabase configurado."}
        </div>
      )}
      {anexos?.length > 0 && (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(210px, 1fr))", gap: 8, marginTop: 10 }}>
          {anexos.map((a) => {
            const ehPdf = a.tipo === "application/pdf" || /\.pdf$/i.test(a.nome);
            return (
              <div key={a.id} style={{ display: "flex", alignItems: "center", gap: 9, border: `1px solid ${t.border}`, borderRadius: 9, padding: "7px 8px", background: t.surface, minWidth: 0 }}>
                <button type="button" onClick={() => abrir(a)} title="Abrir" style={{ display: "flex", alignItems: "center", gap: 9, flex: 1, minWidth: 0, background: "none", border: "none", padding: 0, color: t.text, textAlign: "left" }}>
                  <span style={{ width: 32, height: 32, borderRadius: 7, flexShrink: 0, display: "flex", alignItems: "center", justifyContent: "center", background: ehPdf ? `${t.danger}18` : `${t.primary}18` }}>
                    {ehPdf ? <FileText size={16} color={t.danger} /> : <ImageIcon size={16} color={t.primary} />}
                  </span>
                  <span style={{ minWidth: 0 }}>
                    <span style={{ display: "block", fontSize: 12, fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{a.nome}</span>
                    <span style={{ display: "block", fontSize: 10.5, color: t.textMuted }}>{ehPdf ? "PDF" : "Imagem"} · {fmtTamanho(a.tamanho || 0)}</span>
                  </span>
                </button>
                {removendoId === a.id ? (
                  <button type="button" onClick={() => remover(a)} style={{ ...btnGhost(t), padding: "5px 8px", fontSize: 11, color: t.danger, borderColor: t.danger }}>Remover?</button>
                ) : (
                  <IconBtn t={t} title="Remover anexo" danger onClick={() => setRemovendoId(a.id)}><Trash2 size={12} /></IconBtn>
                )}
              </div>
            );
          })}
        </div>
      )}
      {erro && <div style={{ fontSize: 11.5, color: t.danger, marginTop: 8 }}>{erro}</div>}
    </div>
  );
}

function categoriaPadraoVeiculo(db) {
  const candidatas = ["VEICULO", "VEICULOS", "CARRO", "AUTOMOVEL", "TRANSPORTE"];
  const ativas = (db.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo");
  for (const nome of candidatas) {
    const achou = ativas.find((c) => normalizarNomeCategoria(c.nome) === nome);
    if (achou) return achou.id;
  }
  return "";
}

/* Descrição das despesas de uma OS: "OS 0007 · VEÍCULO [· DOCUMENTO/ACESSÓRIO] [· OFICINA]" (a parcela "(1/12)" é acrescentada depois) */
function descricaoBaseOS(os, veiculo) {
  const oficinaTxt = String(os.oficina || "").trim();
  return `${fmtNumeroOS(os.numero)} · ${(veiculo?.nome || "VEÍCULO").toUpperCase()}${os.tipo === "Documento" ? " · DOCUMENTO" : os.tipo === "Acessório" ? " · ACESSÓRIO" : ""}${oficinaTxt ? ` · ${aplicaCaixa(oficinaTxt)}` : ""}`;
}

/* Monta as transações (despesa à vista ou parcelada) geradas por uma OS */
function gerarTransacoesOS(os, veiculo) {
  const pg = os.pagamento || {};
  const total = totalOS(os);
  const parcelas = Math.max(1, Number(pg.parcelas) || 1);
  const grupoId = uid();
  const valorParcela = Math.round((total / parcelas) * 100) / 100;
  const base = descricaoBaseOS(os, veiculo);
  let acumulado = 0;
  const transacoes = Array.from({ length: parcelas }, (_, i) => {
    const valor = i === parcelas - 1 ? Math.round((total - acumulado) * 100) / 100 : valorParcela;
    acumulado += valorParcela;
    const quitadaAgora = i === 0 && pg.jaPaga;
    return {
      id: uid(), tipo: "Despesa",
      descricao: parcelas > 1 ? `${base} (${i + 1}/${parcelas})` : base,
      valor, data: addMonthsISO(pg.vencimento || os.data, i),
      origemTipo: pg.origemTipo, origemId: pg.origemId,
      categoriaId: pg.categoriaId || null, subcategoriaId: pg.subcategoriaId || null,
      parcelaAtual: i + 1, parcelaTotal: parcelas, grupoParcelamento: grupoId,
      dataInclusao: null, dataRecebimento: null,
      status: quitadaAgora ? "concluido" : "pendente",
      dataBaixa: quitadaAgora ? hojeISO() : null,
      contaPagamentoId: quitadaAgora && pg.origemTipo === "conta" ? pg.origemId : null,
      osId: os.id, osNumero: os.numero, osData: os.data, osTotal: total, veiculoId: os.veiculoId
    };
  });
  return { grupoId, transacoes };
}

/* ============================================================
   PAINEL DE VEÍCULOS — visão geral de despesas, consumo e custo por km
   Fonte dos gastos: OS lançadas/registradas (manutenção e documentos) + abastecimentos.
   ============================================================ */
const TIPOS_GASTO_VEICULO = [
  { id: "manutencao", label: "Manutenção" },
  { id: "acessorios", label: "Acessórios" },
  { id: "documentos", label: "Documentos" },
  { id: "abastecimento", label: "Abastecimento" }
];
const corTipoGasto = (t, id) => (id === "manutencao" ? t.primary : id === "acessorios" ? "#2E9E6B" : id === "documentos" ? "#7C5CC4" : t.accent);

function eventosGastoVeiculos(db) {
  const ev = [];
  (db.ordensServico || []).forEach((o) => {
    if ((o.status === "lancada" || o.status === "registrada") && o.data) {
      ev.push({ data: o.data, veiculoId: o.veiculoId, tipo: secaoDaOS(o), valor: totalOS(o) });
    }
  });
  (db.abastecimentos || []).forEach((a) => {
    if (a.data) ev.push({ data: a.data, veiculoId: a.veiculoId, tipo: "abastecimento", valor: Number(a.valorTotal) || 0 });
  });
  return ev;
}
function somaPorTipo(lista) {
  const r = { manutencao: 0, acessorios: 0, documentos: 0, abastecimento: 0 };
  lista.forEach((e) => { r[e.tipo] += e.valor; });
  r.total = r.manutencao + r.acessorios + r.documentos + r.abastecimento;
  return r;
}
const chaveAnoMes = (ano, mes) => `${ano}-${String(mes + 1).padStart(2, "0")}`;
const fmtBRLCurto = (v) => (Math.abs(v) >= 1000 ? `${(v / 1000).toFixed(1).replace(".", ",").replace(",0", "")}k` : String(Math.round(v)));
const fmtVariacao = (v) => `${v > 0 ? "+" : v < 0 ? "−" : ""}${Math.abs(v).toLocaleString("pt-BR", { maximumFractionDigits: 1 })}%`;

function PainelVeiculos({ t, db }) {
  const hoje = new Date();
  const [ano, setAno] = useState(hoje.getFullYear());
  const [mes, setMes] = useState(-1); // -1 = ano todo
  const [diaIni, setDiaIni] = useState("");
  const [diaFim, setDiaFim] = useState("");
  const [veiculoSel, setVeiculoSel] = useState("todos");

  const veiculos = db.veiculos || [];
  const eventos = useMemo(() => eventosGastoVeiculos(db), [db.ordensServico, db.abastecimentos]); // eslint-disable-line react-hooks/exhaustive-deps
  const evSel = veiculoSel === "todos" ? eventos : eventos.filter((e) => e.veiculoId === veiculoSel);

  const anosDisponiveis = Array.from(new Set([hoje.getFullYear(), ano, ...eventos.map((e) => Number(e.data.slice(0, 4)))])).sort((a, b) => b - a);

  /* ---------- período (ano / mês / dias) ---------- */
  const pad = (n) => String(n).padStart(2, "0");
  const ultimoDia = mes >= 0 ? new Date(ano, mes + 1, 0).getDate() : 31;
  const dIni = Math.min(Math.max(Number(diaIni) || 1, 1), ultimoDia);
  const dFim = Math.max(dIni, Math.min(Math.max(Number(diaFim) || ultimoDia, 1), ultimoDia));
  const ini = mes >= 0 ? `${ano}-${pad(mes + 1)}-${pad(dIni)}` : `${ano}-01-01`;
  const fim = mes >= 0 ? `${ano}-${pad(mes + 1)}-${pad(dFim)}` : `${ano}-12-31`;
  const noPeriodo = (e) => e.data >= ini && e.data <= fim;
  const rotuloPeriodo = mes < 0
    ? `Ano de ${ano}`
    : (dIni === 1 && dFim === ultimoDia ? `${MESES_LONGOS[mes]} de ${ano}` : `${pad(dIni)}/${pad(mes + 1)} a ${pad(dFim)}/${pad(mes + 1)}/${ano}`);
  const filtrando = mes >= 0 || veiculoSel !== "todos" || ano !== hoje.getFullYear();
  const limpar = () => { setAno(hoje.getFullYear()); setMes(-1); setDiaIni(""); setDiaFim(""); setVeiculoSel("todos"); };

  const periodo = somaPorTipo(evSel.filter(noPeriodo));

  /* ---------- série mensal do ano + índices ---------- */
  const serieMensal = MESES.map((nome, i) => ({ mes: nome, idx: i, ...somaPorTipo(evSel.filter((e) => e.data.startsWith(chaveAnoMes(ano, i)))) }));
  const totalAno = serieMensal.reduce((s, m) => s + m.total, 0);
  const mesTop = serieMensal.reduce((melhor, m) => (m.total > (melhor ? melhor.total : 0) ? m : melhor), null);

  const refMes = mes >= 0 ? mes : (ano === hoje.getFullYear() ? hoje.getMonth() : 11);
  const mesAnt = refMes === 0 ? 11 : refMes - 1;
  const anoAnt = refMes === 0 ? ano - 1 : ano;
  const totalDoMes = (a, m) => somaPorTipo(evSel.filter((e) => e.data.startsWith(chaveAnoMes(a, m)))).total;
  const totalRef = totalDoMes(ano, refMes);
  const totalAntMes = totalDoMes(anoAnt, mesAnt);
  const difMes = totalRef - totalAntMes;
  const pctMes = totalAntMes > 0 ? (difMes / totalAntMes) * 100 : null;
  const subiu = difMes > 0;
  const corVar = difMes === 0 ? t.textMuted : (subiu ? t.danger : "#1BAF7A");

  /* ---------- por veículo ---------- */
  const linhas = veiculos
    .filter((v) => veiculoSel === "todos" || v.id === veiculoSel)
    .map((v) => ({ v, ...somaPorTipo(eventos.filter((e) => e.veiculoId === v.id && noPeriodo(e))), consumo: resumoConsumo(db, v.id, ini, fim, "todos") }))
    .filter((l) => l.v.status !== "inativo" || l.total > 0)
    .sort((a, b) => b.total - a.total);
  const maxLpk = Math.max(0, ...linhas.map((l) => l.consumo.lPorKm || 0));
  const maxRsKm = Math.max(0, ...linhas.map((l) => l.consumo.rsPorKm || 0));
  const lider = linhas[0] && linhas[0].total > 0 ? linhas[0] : null;

  const tooltipStyle = { contentStyle: { background: t.surface, border: `1px solid ${t.border}`, borderRadius: 8, fontSize: 12, color: t.text }, itemStyle: { color: t.text }, labelStyle: { color: t.text } };
  const selFiltro = { ...celInput(t), width: "auto", minWidth: 0, colorScheme: t.mode === "dark" ? "dark" : "light" };
  const rotuloFiltro = { fontSize: 11, fontWeight: 600, color: t.textMuted, marginBottom: 4 };
  const cardBase = { background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, boxShadow: t.shadow };

  const dadosPizza = TIPOS_GASTO_VEICULO.map((x) => ({ id: x.id, name: x.label, value: periodo[x.id] })).filter((x) => x.value > 0);

  return (
    <div style={{ marginBottom: 22 }}>
      {/* ---------- Filtros ---------- */}
      <div style={{ ...cardBase, padding: "12px 16px", marginBottom: 14, display: "flex", alignItems: "flex-end", gap: 14, flexWrap: "wrap" }}>
        <div><div style={rotuloFiltro}>Ano</div>
          <select value={ano} onChange={(e) => setAno(Number(e.target.value))} style={selFiltro}>{anosDisponiveis.map((a) => <option key={a} value={a}>{a}</option>)}</select>
        </div>
        <div><div style={rotuloFiltro}>Mês</div>
          <select value={mes} onChange={(e) => { setMes(Number(e.target.value)); setDiaIni(""); setDiaFim(""); }} style={selFiltro}>
            <option value={-1}>Ano todo</option>
            {MESES_LONGOS.map((m, i) => <option key={m} value={i}>{m}</option>)}
          </select>
        </div>
        <div><div style={rotuloFiltro}>Dia inicial</div>
          <input type="number" min="1" max={ultimoDia} disabled={mes < 0} value={mes < 0 ? "" : diaIni} placeholder="1" onChange={(e) => setDiaIni(e.target.value)} style={{ ...selFiltro, width: 74, opacity: mes < 0 ? 0.5 : 1 }} />
        </div>
        <div><div style={rotuloFiltro}>Dia final</div>
          <input type="number" min="1" max={ultimoDia} disabled={mes < 0} value={mes < 0 ? "" : diaFim} placeholder={String(ultimoDia)} onChange={(e) => setDiaFim(e.target.value)} style={{ ...selFiltro, width: 74, opacity: mes < 0 ? 0.5 : 1 }} />
        </div>
        <div><div style={rotuloFiltro}>Veículo</div>
          <select value={veiculoSel} onChange={(e) => setVeiculoSel(e.target.value)} style={{ ...selFiltro, maxWidth: 200 }}>
            <option value="todos">Todos os veículos</option>
            {ordenarPorNome(veiculos).map((v) => <option key={v.id} value={v.id}>{v.nome}</option>)}
          </select>
        </div>
        <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 12 }}>
          <span style={{ fontSize: 12, color: t.textMuted, display: "flex", alignItems: "center", gap: 5 }}><Calendar size={13} /> {rotuloPeriodo}</span>
          {filtrando && <button onClick={limpar} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600 }}><X size={13} /> limpar</button>}
        </div>
      </div>

      {/* ---------- KPIs ---------- */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(190px, 1fr))", gap: 12, marginBottom: 12 }}>
        <div style={{ ...cardBase, padding: "14px 16px", borderTop: `3px solid ${t.text}` }}>
          <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 6 }}>Total no período</div>
          <div className="mono" style={{ fontSize: 22, fontWeight: 700 }}>{fmtBRL(periodo.total)}</div>
          <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 4 }}>{rotuloPeriodo}</div>
        </div>
        {TIPOS_GASTO_VEICULO.map((x) => {
          const cor = corTipoGasto(t, x.id);
          const pct = periodo.total > 0 ? (periodo[x.id] / periodo.total) * 100 : 0;
          return (
            <div key={x.id} style={{ ...cardBase, padding: "14px 16px", borderTop: `3px solid ${cor}` }}>
              <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 6 }}>{x.label}</div>
              <div className="mono" style={{ fontSize: 22, fontWeight: 700 }}>{fmtBRL(periodo[x.id])}</div>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 8 }}>
                <div style={{ flex: 1, height: 5, borderRadius: 3, background: t.surfaceAlt, overflow: "hidden" }}><div style={{ width: `${pct}%`, height: "100%", background: cor }} /></div>
                <span style={{ fontSize: 11.5, color: t.textMuted, minWidth: 36, textAlign: "right" }}>{pct.toLocaleString("pt-BR", { maximumFractionDigits: 0 })}%</span>
              </div>
            </div>
          );
        })}
      </div>

      {/* ---------- Índices ---------- */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(260px, 1fr))", gap: 12, marginBottom: 12 }}>
        <div style={{ ...cardBase, padding: "14px 16px" }}>
          <div style={{ fontSize: 12, color: t.textMuted, display: "flex", alignItems: "center", gap: 6, marginBottom: 8 }}><TrendingUp size={14} color={t.accent} /> Mês que mais gastou em {ano}</div>
          {mesTop ? (<>
            <div style={{ display: "flex", alignItems: "baseline", gap: 10, flexWrap: "wrap" }}>
              <span className="display" style={{ fontSize: 20, fontWeight: 700 }}>{MESES_LONGOS[mesTop.idx]}</span>
              <span className="mono" style={{ fontSize: 16, fontWeight: 700, color: t.danger }}>{fmtBRL(mesTop.total)}</span>
            </div>
            <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 5 }}>{totalAno > 0 ? `${((mesTop.total / totalAno) * 100).toLocaleString("pt-BR", { maximumFractionDigits: 0 })}% do gasto do ano` : ""}</div>
          </>) : <div style={{ fontSize: 13, color: t.textMuted }}>Sem gastos registrados em {ano}.</div>}
        </div>

        <div style={{ ...cardBase, padding: "14px 16px" }}>
          <div style={{ fontSize: 12, color: t.textMuted, display: "flex", alignItems: "center", gap: 6, marginBottom: 8 }}>
            {subiu ? <ArrowUpCircle size={14} color={corVar} /> : difMes < 0 ? <ArrowDownCircle size={14} color={corVar} /> : <ArrowLeftRight size={14} color={corVar} />}
            {MESES_LONGOS[refMes]} vs {MESES_LONGOS[mesAnt]}
          </div>
          {totalRef === 0 && totalAntMes === 0 ? <div style={{ fontSize: 13, color: t.textMuted }}>Sem gastos nos dois meses.</div> : (<>
            <div style={{ display: "flex", alignItems: "baseline", gap: 10, flexWrap: "wrap" }}>
              <span className="mono" style={{ fontSize: 20, fontWeight: 700, color: corVar }}>{difMes > 0 ? "+" : difMes < 0 ? "−" : ""}{fmtBRL(Math.abs(difMes))}</span>
              {pctMes != null
                ? <span style={{ fontSize: 12, fontWeight: 700, color: corVar, background: `${corVar}1A`, padding: "2px 8px", borderRadius: 6 }}>{fmtVariacao(pctMes)}</span>
                : <span style={{ fontSize: 11.5, color: t.textMuted }}>sem base no mês anterior</span>}
            </div>
            <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 5 }}>
              {difMes === 0 ? "Mesmo gasto" : subiu ? "Gastou a mais" : "Gastou a menos"}: {fmtBRL(totalRef)} em {MESES[refMes]} contra {fmtBRL(totalAntMes)} em {MESES[mesAnt]}
            </div>
          </>)}
        </div>

        <div style={{ ...cardBase, padding: "14px 16px" }}>
          <div style={{ fontSize: 12, color: t.textMuted, display: "flex", alignItems: "center", gap: 6, marginBottom: 8 }}><Car size={14} color={t.primary} /> Veículo que mais gastou no período</div>
          {lider ? (<>
            <div style={{ display: "flex", alignItems: "baseline", gap: 10, flexWrap: "wrap" }}>
              <span className="display" style={{ fontSize: 18, fontWeight: 700 }}>{lider.v.nome}</span>
              <span className="mono" style={{ fontSize: 16, fontWeight: 700, color: t.danger }}>{fmtBRL(lider.total)}</span>
            </div>
            <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 5 }}>{periodo.total > 0 ? `${((lider.total / periodo.total) * 100).toLocaleString("pt-BR", { maximumFractionDigits: 0 })}% do total` : ""}</div>
          </>) : <div style={{ fontSize: 13, color: t.textMuted }}>Sem gastos no período.</div>}
        </div>
      </div>

      {/* ---------- Gráficos ---------- */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(320px, 1fr))", gap: 12, marginBottom: 12 }}>
        <div style={{ ...cardBase, padding: 18, gridColumn: "span 2", minWidth: 0 }}>
          <div className="display" style={{ fontSize: 14.5, fontWeight: 600 }}>Gastos por mês — {ano}</div>
          <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 8 }}>Clique em uma barra para filtrar o mês</div>
          {totalAno === 0 ? <EmptyChart t={t} /> : (
            <div style={{ width: "100%", height: 250, cursor: "pointer" }}>
              <ResponsiveContainer>
                <BarChart data={serieMensal} margin={{ top: 6, right: 6, left: -10, bottom: 0 }} onClick={(st) => { if (st && st.activeTooltipIndex != null) setMes(st.activeTooltipIndex === mes ? -1 : st.activeTooltipIndex); }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={t.border} vertical={false} />
                  <XAxis dataKey="mes" tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} />
                  <YAxis tick={{ fill: t.textMuted, fontSize: 11 }} axisLine={false} tickLine={false} tickFormatter={fmtBRLCurto} />
                  <Tooltip {...tooltipStyle} cursor={{ fill: `${t.primary}12` }} formatter={(v, nome) => [fmtBRL(v), nome]} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                  {TIPOS_GASTO_VEICULO.map((x) => (
                    <Bar key={x.id} dataKey={x.id} name={x.label} stackId="g" fill={corTipoGasto(t, x.id)}>
                      {serieMensal.map((m) => <Cell key={m.idx} fillOpacity={mes < 0 || mes === m.idx ? 1 : 0.3} />)}
                    </Bar>
                  ))}
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>

        <div style={{ ...cardBase, padding: 18, minWidth: 0 }}>
          <div className="display" style={{ fontSize: 14.5, fontWeight: 600 }}>Distribuição dos gastos</div>
          <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 8 }}>{rotuloPeriodo}</div>
          {dadosPizza.length === 0 ? <EmptyChart t={t} /> : (
            <div style={{ width: "100%", height: 250, position: "relative" }}>
              <ResponsiveContainer>
                <PieChart>
                  <Pie data={dadosPizza} dataKey="value" nameKey="name" innerRadius="58%" outerRadius="85%" paddingAngle={2} stroke="none">
                    {dadosPizza.map((d) => <Cell key={d.id} fill={corTipoGasto(t, d.id)} />)}
                  </Pie>
                  <Tooltip {...tooltipStyle} formatter={(v, nome) => [fmtBRL(v), nome]} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                </PieChart>
              </ResponsiveContainer>
              <div style={{ position: "absolute", top: "40%", left: 0, right: 0, textAlign: "center", pointerEvents: "none" }}>
                <div style={{ fontSize: 11, color: t.textMuted }}>Total</div>
                <div className="mono" style={{ fontSize: 15, fontWeight: 700 }}>{fmtBRL(periodo.total)}</div>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* ---------- Desempenho por veículo ---------- */}
      <div style={{ ...cardBase, padding: 0, overflow: "hidden" }}>
        <div style={{ padding: "14px 18px 6px" }}>
          <div className="display" style={{ fontSize: 14.5, fontWeight: 600 }}>Desempenho por veículo</div>
          <div style={{ fontSize: 12, color: t.textMuted }}>Despesas e consumo no período · consumo calculado entre abastecimentos consecutivos</div>
        </div>
        {linhas.length === 0 ? <EmptyState t={t} text="Nenhum veículo para exibir." /> : (
          <div style={{ overflowX: "auto" }} className="scrollbar">
            <table style={{ width: "100%", minWidth: 940, borderCollapse: "collapse", fontSize: 13 }}>
              <thead>
                <tr style={{ textAlign: "left", color: t.textMuted }}>
                  <th style={{ ...thStyle, padding: "10px 18px" }}>Veículo</th>
                  <th style={{ ...thStyle, padding: "10px 12px", textAlign: "right" }}>Manutenção</th>
                  <th style={{ ...thStyle, padding: "10px 12px", textAlign: "right" }}>Acessórios</th>
                  <th style={{ ...thStyle, padding: "10px 12px", textAlign: "right" }}>Documentos</th>
                  <th style={{ ...thStyle, padding: "10px 12px", textAlign: "right" }}>Abastecimento</th>
                  <th style={{ ...thStyle, padding: "10px 12px", textAlign: "right" }}>Total</th>
                  <th style={{ ...thStyle, padding: "10px 12px", textAlign: "right" }}>Km rodado</th>
                  <th style={{ ...thStyle, padding: "10px 12px", minWidth: 150 }}>Litro por km</th>
                  <th style={{ ...thStyle, padding: "10px 18px 10px 12px", minWidth: 150 }}>R$ por km</th>
                </tr>
              </thead>
              <tbody>
                {linhas.map((l) => (
                  <tr key={l.v.id} style={{ opacity: l.v.status === "inativo" ? 0.55 : 1 }}>
                    <td style={{ ...tdStyle(t), padding: "11px 18px" }}>
                      <div style={{ fontWeight: 700 }}>{l.v.nome}</div>
                      <div style={{ fontSize: 11, color: t.textMuted }}>{l.v.ano || "—"}{l.v.cor ? ` · ${l.v.cor}` : ""}</div>
                    </td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "11px 12px", textAlign: "right" }}>{fmtBRL(l.manutencao)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "11px 12px", textAlign: "right" }}>{fmtBRL(l.acessorios)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "11px 12px", textAlign: "right" }}>{fmtBRL(l.documentos)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "11px 12px", textAlign: "right" }}>{fmtBRL(l.abastecimento)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "11px 12px", textAlign: "right", fontWeight: 700, color: t.danger }}>{fmtBRL(l.total)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "11px 12px", textAlign: "right", color: l.consumo.dist ? t.text : t.textMuted }}>{l.consumo.dist ? fmtKm(l.consumo.dist) : "—"}</td>
                    <td style={{ ...tdStyle(t), padding: "11px 12px" }}>
                      {l.consumo.lPorKm == null ? <span style={{ color: t.textMuted }}>—</span> : (<>
                        <div style={{ display: "flex", alignItems: "baseline", gap: 6 }}><span className="mono" style={{ fontWeight: 700 }}>{fmtDec(l.consumo.lPorKm, 3)}</span><span style={{ fontSize: 11, color: t.textMuted }}>{fmtDec(l.consumo.kmPorL, 1)} km/L</span></div>
                        <div style={{ height: 4, borderRadius: 2, background: t.surfaceAlt, marginTop: 5 }}><div style={{ width: `${maxLpk > 0 ? (l.consumo.lPorKm / maxLpk) * 100 : 0}%`, height: "100%", borderRadius: 2, background: corTipoGasto(t, "abastecimento") }} /></div>
                      </>)}
                    </td>
                    <td style={{ ...tdStyle(t), padding: "11px 18px 11px 12px" }}>
                      {l.consumo.rsPorKm == null ? <span style={{ color: t.textMuted }}>—</span> : (<>
                        <span className="mono" style={{ fontWeight: 700 }}>{fmtBRL(l.consumo.rsPorKm)}</span>
                        <div style={{ height: 4, borderRadius: 2, background: t.surfaceAlt, marginTop: 5 }}><div style={{ width: `${maxRsKm > 0 ? (l.consumo.rsPorKm / maxRsKm) * 100 : 0}%`, height: "100%", borderRadius: 2, background: t.primary }} /></div>
                      </>)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}

/* ============================================================
   LISTA DE COMPRAS — planejamento de compras, analisador de saldo e evolução para conta a pagar
   Item: { id, descricao, valor, urgencia: leve|media|alta, categoriaId, subcategoriaId, status: aberto|comprado,
           criadoEm, dataCompra?, valorPago?, pagamento?, grupoTransacoes? }
   ============================================================ */
const URGENCIAS_COMPRA = [
  { id: "alta", label: "Alta", rank: 0, cor: "#D6453D" },
  { id: "media", label: "Média", rank: 1, cor: "#B8862E" },
  { id: "leve", label: "Leve", rank: 2, cor: "#1BAF7A" }
];
const urgenciaCompra = (id) => URGENCIAS_COMPRA.find((u) => u.id === id) || URGENCIAS_COMPRA[2];
const RESERVA_COMPRAS = 0.5; // fração do saldo do mês que deve ser preservada
const hexParaRgb = (hex) => {
  const h = String(hex || "#6B7280").replace("#", "");
  const n = parseInt(h.length === 3 ? h.split("").map((c) => c + c).join("") : h, 16);
  return Number.isNaN(n) ? [107, 114, 128] : [(n >> 16) & 255, (n >> 8) & 255, n & 255];
};
const nomeMesCurto = (m) => MESES[m].toLowerCase();

/* Categorias de despesa que o usuário pode escolher (sem as categorias internas de sistema) */
const CATEGORIAS_SISTEMA_NOMES = ["PAGAMENTO DE FATURA", "TRANSFERÊNCIA ENTRE CONTAS"];
const ehCategoriaSistema = (c) => CATEGORIAS_SISTEMA_NOMES.includes(String(c?.nome || "").trim().toUpperCase());

/* Saldo de cada mês (atual + próximos), com a mesma conta do Painel Geral: receitas − despesas do mês.
   Meses futuros sem receita (ou sem despesa) lançada usam a média dos 3 meses anteriores e ficam marcados como estimados. */
function saldoProjetadoMeses(db, qtdFuturos = 12) {
  const hoje = new Date();
  const mapa = {};
  (db.transacoes || []).forEach((tx) => {
    if (tx.status === "cancelado" || !tx.data || (tx.origemTipo === "conta" && tx.grupoPagamentoFatura)) return;
    const k = `${tx.tipo}|${tx.data.slice(0, 7)}`;
    mapa[k] = (mapa[k] || 0) + (Number(tx.valor) || 0);
  });
  (db.transacoes || []).forEach((tx) => {
    if (tx.status !== "cancelado" && tx.origemTipo === "conta" && tx.grupoPagamentoFatura && Number(tx.estornoValor) > 0 && tx.data) {
      const k = `Despesa|${tx.data.slice(0, 7)}`;
      mapa[k] = (mapa[k] || 0) - Number(tx.estornoValor);
    }
  });
  const val = (tipo, a, m) => mapa[`${tipo}|${a}-${String(m + 1).padStart(2, "0")}`] || 0;
  const passados = [1, 2, 3].map((i) => new Date(hoje.getFullYear(), hoje.getMonth() - i, 1));
  const media = (tipo) => {
    const vs = passados.map((d) => val(tipo, d.getFullYear(), d.getMonth())).filter((v) => v > 0);
    return vs.length ? vs.reduce((s, v) => s + v, 0) / vs.length : 0;
  };
  const mediaRec = media("Receita");
  const mediaDes = media("Despesa");
  return Array.from({ length: qtdFuturos + 1 }, (_, i) => {
    const d = new Date(hoje.getFullYear(), hoje.getMonth() + i, 1);
    const ano = d.getFullYear(), mes = d.getMonth();
    let receitas = val("Receita", ano, mes), despesas = val("Despesa", ano, mes), estimado = false;
    if (i > 0 && receitas === 0) { receitas = mediaRec; estimado = true; }
    if (i > 0 && despesas === 0) { despesas = mediaDes; estimado = true; }
    const saldo = receitas - despesas;
    return { i, ano, mes, receitas, despesas, saldo, orcamento: Math.max(saldo, 0) * (1 - RESERVA_COMPRAS), estimado };
  });
}

/* Distribui os itens a comprar: à vista no mês atual, parcelado (só urgência alta) ou adiar.
   Regra: nunca usar mais de 50% do saldo de cada mês. */
function analisarCompras(db, itens) {
  const meses = saldoProjetadoMeses(db, 12);
  const usado = meses.map(() => 0);
  const livre = (i) => meses[i].orcamento - usado[i];
  const eps = 0.005;
  const ordem = [...itens].sort((a, b) => urgenciaCompra(a.urgencia).rank - urgenciaCompra(b.urgencia).rank || (Number(a.valor) || 0) - (Number(b.valor) || 0));
  const aVista = [], parcelar = [], adiar = [];

  ordem.forEach((item) => {
    const valor = Number(item.valor) || 0;
    if (valor <= livre(0) + eps) { aVista.push(item); usado[0] += valor; return; }
    if (item.urgencia === "alta") {
      for (let n = 2; n <= 12; n++) {
        const parcela = Math.ceil((valor / n) * 100) / 100;
        const ultima = Math.round((valor - parcela * (n - 1)) * 100) / 100;
        let cabe = true;
        for (let k = 1; k <= n; k++) { if ((k === n ? Math.max(ultima, 0) : parcela) > livre(k) + eps) { cabe = false; break; } }
        if (cabe) {
          for (let k = 1; k <= n; k++) usado[k] += k === n ? Math.max(ultima, 0) : parcela;
          parcelar.push({ item, n, parcela, ultima, meses: meses.slice(1, n + 1) });
          return;
        }
      }
      adiar.push({ item, motivo: "semPlano" });
      return;
    }
    let cabeEm = null;
    for (let k = 1; k <= 12; k++) { if (valor <= livre(k) + eps) { cabeEm = meses[k]; break; } }
    adiar.push({ item, motivo: cabeEm ? "cabeDepois" : "semPrevisao", cabeEm });
  });

  let ultimoUsado = 0;
  usado.forEach((u, i) => { if (u > 0) ultimoUsado = i; });
  const compromisso = meses.slice(0, ultimoUsado + 1).map((m, i) => ({ ...m, usado: usado[i], preservado: m.saldo > 0 ? (m.saldo - usado[i]) / m.saldo : 0 }));
  return { meses: compromisso, mesAtual: meses[0], aVista, parcelar, adiar, totalAVista: usado[0] };
}

/* Despesas geradas ao comprar um item (à vista ou parceladas, em conta ou cartão) */
function gerarTransacoesCompra(item, pg, valorTotal) {
  const total = Number(valorTotal) || 0;
  const parcelas = Math.max(1, Number(pg.parcelas) || 1);
  const grupoId = uid();
  const valorParcela = Math.round((total / parcelas) * 100) / 100;
  const base = `COMPRA · ${String(item.descricao || "").toUpperCase()}`;
  let acumulado = 0;
  const transacoes = Array.from({ length: parcelas }, (_, i) => {
    const valor = i === parcelas - 1 ? Math.round((total - acumulado) * 100) / 100 : valorParcela;
    acumulado += valorParcela;
    const quitadaAgora = i === 0 && pg.jaPaga;
    return {
      id: uid(), tipo: "Despesa",
      descricao: parcelas > 1 ? `${base} (${i + 1}/${parcelas})` : base,
      valor, data: addMonthsISO(pg.vencimento || hojeISO(), i),
      origemTipo: pg.origemTipo, origemId: pg.origemId,
      categoriaId: pg.categoriaId || null, subcategoriaId: pg.subcategoriaId || null,
      parcelaAtual: i + 1, parcelaTotal: parcelas, grupoParcelamento: grupoId,
      dataInclusao: null, dataRecebimento: null,
      status: quitadaAgora ? "concluido" : "pendente",
      dataBaixa: quitadaAgora ? hojeISO() : null,
      contaPagamentoId: quitadaAgora && pg.origemTipo === "conta" ? pg.origemId : null,
      compraId: item.id
    };
  });
  return { grupoId, transacoes };
}

/* Vencimento do cartão no mês seguinte (usado nas sugestões de parcelamento, que começam no próximo mês) */
function vencimentoCartaoProximoMes(dia) {
  const hoje = new Date();
  const ultimo = new Date(hoje.getFullYear(), hoje.getMonth() + 2, 0).getDate();
  const d = new Date(hoje.getFullYear(), hoje.getMonth() + 1, Math.min(Number(dia) || 1, ultimo));
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}
const listaMesesTexto = (meses) => {
  const nomes = meses.map((m) => nomeMesCurto(m.mes));
  return nomes.length <= 3 ? nomes.join(", ").replace(/, ([^,]*)$/, nomes.length > 1 ? " e $1" : ", $1") : `${nomes[0]} a ${nomes[nomes.length - 1]}`;
};

/* PDF da lista (itens a comprar), separado por categoria, com linha pontilhada entre as categorias */
async function gerarPdfListaCompras({ db, itens }) {
  const { jsPDF } = await import("jspdf");
  if (!itens.length) return;
  const doc = new jsPDF({ unit: "mm", format: "a4" });
  const W = doc.internal.pageSize.getWidth();
  const H = doc.internal.pageSize.getHeight();
  const M = 14;
  const larg = W - 2 * M;
  const azul = [42, 120, 214], cinza = [92, 91, 86], laranja = [235, 104, 52];
  const categorias = db.categorias || [], subcategorias = db.subcategorias || [];
  let y = 0;
  const novaPaginaSe = (h) => { if (y + h > H - 18) { doc.addPage(); y = 18; } };
  const texto = (str, x, o = {}) => {
    doc.setFont("helvetica", o.bold ? "bold" : "normal"); doc.setFontSize(o.size || 9.5);
    doc.setTextColor(...(o.cor || [20, 20, 20]));
    doc.text(str, x, y, o.align ? { align: o.align } : undefined);
  };
  const tracejado = () => { doc.setDrawColor(130); doc.setLineWidth(0.3); doc.setLineDashPattern([0.7, 1.1], 0); doc.line(M, y, W - M, y); doc.setLineDashPattern([], 0); };

  const total = itens.reduce((s, i) => s + (Number(i.valor) || 0), 0);
  doc.setFillColor(...azul); doc.rect(0, 0, W, 26, "F");
  doc.setTextColor(255); doc.setFont("helvetica", "bold"); doc.setFontSize(15); doc.text("LISTA DE COMPRAS", M, 12);
  doc.setFont("helvetica", "normal"); doc.setFontSize(9.5);
  doc.text(`Gerada em ${dataBR(hojeISO())}`, M, 20);
  doc.text(`${itens.length} ${itens.length === 1 ? "item a comprar" : "itens a comprar"}`, W - M, 20, { align: "right" });

  y = 36;
  texto("TOTAL DA LISTA", M, { size: 8, cor: cinza }); y += 6;
  texto(fmtBRL(total), M, { size: 15, bold: true, cor: laranja }); y += 11;

  const grupos = new Map();
  itens.forEach((i) => { const k = i.categoriaId || ""; if (!grupos.has(k)) grupos.set(k, []); grupos.get(k).push(i); });
  const lista = Array.from(grupos.entries()).map(([id, its]) => {
    const cat = categorias.find((c) => c.id === id);
    return { id, nome: cat ? cat.nome : "Sem categoria", cor: hexParaRgb(cat?.cor), its: its.sort((a, b) => urgenciaCompra(a.urgencia).rank - urgenciaCompra(b.urgencia).rank || (Number(b.valor) || 0) - (Number(a.valor) || 0)), total: its.reduce((s, i) => s + (Number(i.valor) || 0), 0) };
  }).sort((a, b) => b.total - a.total);

  lista.forEach((g) => {
    novaPaginaSe(8 + 14);
    doc.setFillColor(238, 240, 237); doc.rect(M, y - 5, larg, 8, "F");
    doc.setFillColor(...g.cor); doc.rect(M, y - 5, 1.8, 8, "F");
    texto(`${g.nome.toUpperCase()}  (${g.its.length})`, M + 5, { size: 10.5, bold: true });
    texto(fmtBRL(g.total), W - M - 2, { size: 10, bold: true, cor: laranja, align: "right" });
    y += 8.5;
    g.its.forEach((i) => {
      const sub = subcategorias.find((s) => s.id === i.subcategoriaId);
      const u = urgenciaCompra(i.urgencia);
      const partes = doc.splitTextToSize(`${i.descricao}${sub ? `  ·  ${sub.nome}` : ""}`, larg - 40);
      novaPaginaSe(partes.length * 4.6 + 8);
      partes.forEach((p, idx) => { texto(p, M + 2, { size: 10, bold: idx === 0 }); if (idx === 0) texto(fmtBRL(i.valor), W - M - 2, { size: 10, bold: true, align: "right" }); y += 4.6; });
      texto(`Urgência ${u.label.toLowerCase()}`, M + 2, { size: 8.6, bold: true, cor: hexParaRgb(u.cor) });
      y += 5.4;
    });
    y += 0.5; tracejado(); y += 8;
  });

  novaPaginaSe(14 + lista.length * 6);
  texto("RESUMO POR CATEGORIA", M, { size: 9, bold: true, cor: cinza }); y += 6;
  lista.forEach((g) => { texto(g.nome, M + 2, { size: 10 }); texto(fmtBRL(g.total), W - M - 2, { size: 10, bold: true, align: "right" }); y += 5.6; });
  y += 2; doc.setDrawColor(60); doc.setLineWidth(0.3); doc.line(M, y - 4.6, W - M, y - 4.6);
  texto("TOTAL GERAL", M + 2, { size: 10.5, bold: true });
  texto(fmtBRL(total), W - M - 2, { size: 11, bold: true, cor: laranja, align: "right" });

  const n = doc.getNumberOfPages();
  for (let p = 1; p <= n; p++) {
    doc.setPage(p); doc.setFont("helvetica", "normal"); doc.setFontSize(8); doc.setTextColor(150);
    doc.text(`Orçamento Familiar · gerado em ${new Date().toLocaleString("pt-BR")}`, M, H - 8);
    doc.text(`${p}/${n}`, W - M, H - 8, { align: "right" });
  }
  doc.save(`lista-de-compras_${hojeISO()}.pdf`);
}

/* ---------- Janela: nova compra / editar ---------- */
function ModalItemCompra({ t, db, dado, onClose, onSave }) {
  const [descricao, setDescricao] = useState(dado?.descricao || "");
  const [centavos, setCentavos] = useState(dado?.valor ? Math.round(Number(dado.valor) * 100) : 0);
  const [urgencia, setUrgencia] = useState(dado?.urgencia || "media");
  const [categoriaId, setCategoriaId] = useState(dado?.categoriaId || "");
  const [subcategoriaId, setSubcategoriaId] = useState(dado?.subcategoriaId || "");
  const categorias = ordenarPorNome((db.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo" && !ehCategoriaSistema(c)));
  const subs = ordenarPorNome((db.subcategorias || []).filter((s) => s.categoriaId === categoriaId && s.status === "ativo"));
  const valido = descricao.trim().length > 0 && centavos > 0;
  return (
    <ModalShell t={t} title={dado ? "Editar compra" : "Nova compra"} onClose={onClose} maxWidth={420}>
      <Field label="Descrição" t={t} icon={<StickyNote size={14} />}>
        <input value={descricao} onChange={(e) => setDescricao(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: GELADEIRA, PNEUS, TÊNIS…" autoFocus />
      </Field>
      <Field label="Valor" t={t} icon={<DollarSign size={14} />}>
        <CurrencyInput centavos={centavos} onChange={setCentavos} t={t} placeholder="0,00" />
      </Field>
      <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 6 }}>Urgência</div>
      <div style={{ display: "flex", gap: 8, marginBottom: 13 }}>
        {[...URGENCIAS_COMPRA].reverse().map((u) => {
          const ativo = urgencia === u.id;
          return (
            <button key={u.id} type="button" onClick={() => setUrgencia(u.id)} style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 6, padding: "10px 8px", borderRadius: 10, border: `1.5px solid ${ativo ? u.cor : t.border}`, background: ativo ? `${u.cor}18` : "transparent", color: ativo ? u.cor : t.text, fontWeight: 700, fontSize: 13 }}>
              {u.id === "alta" && <Flame size={14} />} {u.label}
            </button>
          );
        })}
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 8 }}>
        <Field label="Categoria" t={t} icon={<Tags size={14} />}>
          <select value={categoriaId} onChange={(e) => { setCategoriaId(e.target.value); setSubcategoriaId(""); }} style={selectStyle(t)}>
            <option value="">Sem categoria</option>
            {categorias.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
          </select>
        </Field>
        <Field label="Subcategoria" t={t} icon={<Tags size={14} />}>
          <select value={subcategoriaId} onChange={(e) => setSubcategoriaId(e.target.value)} disabled={!categoriaId} style={{ ...selectStyle(t), opacity: categoriaId ? 1 : 0.5 }}>
            <option value="">{categoriaId ? "Sem subcategoria" : "Selecione a categoria"}</option>
            {subs.map((s) => <option key={s.id} value={s.id}>{s.nome}</option>)}
          </select>
        </Field>
      </div>
      <button disabled={!valido} onClick={() => onSave({ id: dado?.id, descricao: descricao.trim(), valor: centavos / 100, urgencia, categoriaId: categoriaId || null, subcategoriaId: categoriaId ? (subcategoriaId || null) : null })} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}>
        <Check size={15} /> {dado ? "Salvar alterações" : "Adicionar à lista"}
      </button>
    </ModalShell>
  );
}

/* ---------- Janela: comprar (evoluir o item para conta a pagar nas Transações) ---------- */
function ModalComprarItem({ t, db, item, sugestao, onClose, onConfirm }) {
  const contasAtivas = (db.contas || []).filter((c) => c.status === "ativo");
  const cartoesAtivos = (db.cartoes || []).filter((c) => c.status === "ativo");
  const cartaoSug = sugestao?.cartaoId ? cartoesAtivos.find((c) => c.id === sugestao.cartaoId) : null;
  const [centavos, setCentavos] = useState(Math.round((Number(item.valor) || 0) * 100));
  const [origem, setOrigem] = useState(cartaoSug ? `cartao:${cartaoSug.id}` : "");
  const [parcelas, setParcelas] = useState(sugestao?.parcelas || 1);
  const [vencimento, setVencimento] = useState(cartaoSug ? vencimentoCartaoProximoMes(cartaoSug.diaVencimento) : hojeISO());
  const [categoriaId, setCategoriaId] = useState(item.categoriaId || "");
  const [subcategoriaId, setSubcategoriaId] = useState(item.subcategoriaId || "");
  const [jaPaga, setJaPaga] = useState(false);
  const [origemTipo, origemId] = origem ? origem.split(":") : ["", ""];
  const nParcelas = Math.max(1, Number(parcelas) || 1);
  const valor = centavos / 100;
  const categorias = ordenarPorNome((db.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo" && !ehCategoriaSistema(c)));
  const subs = ordenarPorNome((db.subcategorias || []).filter((s) => s.categoriaId === categoriaId && s.status === "ativo"));
  const cat = (db.categorias || []).find((c) => c.id === item.categoriaId);
  const sub = (db.subcategorias || []).find((s) => s.id === item.subcategoriaId);
  const u = urgenciaCompra(item.urgencia);
  const escolherOrigem = (v) => {
    setOrigem(v);
    const [tp, id] = v.split(":");
    if (tp === "cartao") {
      const c = cartoesAtivos.find((x) => x.id === id);
      const venc = c ? (sugestao ? vencimentoCartaoProximoMes(c.diaVencimento) : proximaDataDoMes(c.diaVencimento)) : null;
      if (venc) setVencimento(venc);
      setJaPaga(false);
    } else if (tp === "conta") setVencimento(hojeISO());
  };
  const valido = valor > 0 && !!origemTipo && !!vencimento;
  return (
    <ModalShell t={t} title="Comprar item" onClose={onClose} maxWidth={460}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, border: `1px solid ${t.border}`, borderLeft: `4px solid ${u.cor}`, borderRadius: 10, padding: "9px 12px", marginBottom: 14 }}>
        <div style={{ minWidth: 0 }}>
          <div style={{ fontWeight: 700 }}>{item.descricao}</div>
          <div style={{ fontSize: 11.5, color: t.textMuted }}>{cat ? cat.nome : "Sem categoria"}{sub ? ` · ${sub.nome}` : ""}</div>
        </div>
        <strong className="mono" style={{ whiteSpace: "nowrap" }}>{fmtBRL(item.valor)}</strong>
      </div>

      <Field label="Valor final da compra" t={t} icon={<DollarSign size={14} />}>
        <CurrencyInput centavos={centavos} onChange={setCentavos} t={t} placeholder="0,00" />
      </Field>

      <div style={{ background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 12, padding: "12px 12px 2px", marginBottom: 14 }}>
        <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, marginBottom: 10, display: "flex", alignItems: "center", gap: 6 }}><Wallet size={14} /> Pagamento</div>
        <Field label="Pagar com" t={t} icon={origemTipo === "cartao" ? <CreditCard size={14} /> : <Wallet size={14} />}>
          <select value={origem} onChange={(e) => escolherOrigem(e.target.value)} style={selectStyle(t)}>
            <option value="">Selecione conta ou cartão</option>
            {contasAtivas.length > 0 && <optgroup label="Contas">{contasAtivas.map((c) => <option key={c.id} value={`conta:${c.id}`}>{c.nomeConta}</option>)}</optgroup>}
            {cartoesAtivos.length > 0 && <optgroup label="Cartões de crédito">{cartoesAtivos.map((c) => <option key={c.id} value={`cartao:${c.id}`}>{c.nome}</option>)}</optgroup>}
          </select>
        </Field>
        <div style={{ display: "grid", gridTemplateColumns: "minmax(0,0.8fr) minmax(0,1.2fr)", gap: 8 }}>
          <Field label="Parcelas" t={t} icon={<Repeat size={14} />}>
            <input type="number" min="1" max="36" value={parcelas} onChange={(e) => setParcelas(e.target.value)} style={inputStyle(t)} />
          </Field>
          <Field label={nParcelas > 1 ? "1º vencimento" : "Vencimento"} t={t} icon={<CalendarClock size={14} />}>
            <input type="date" value={vencimento} onChange={(e) => setVencimento(e.target.value)} style={inputStyle(t)} />
          </Field>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 8 }}>
          <Field label="Categoria" t={t} icon={<Tags size={14} />}>
            <select value={categoriaId} onChange={(e) => { setCategoriaId(e.target.value); setSubcategoriaId(""); }} style={selectStyle(t)}>
              <option value="">Sem categoria</option>
              {categorias.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
            </select>
          </Field>
          <Field label="Subcategoria" t={t} icon={<Tags size={14} />}>
            <select value={subcategoriaId} onChange={(e) => setSubcategoriaId(e.target.value)} disabled={!categoriaId} style={{ ...selectStyle(t), opacity: categoriaId ? 1 : 0.5 }}>
              <option value="">{categoriaId ? "Sem subcategoria" : "Selecione a categoria"}</option>
              {subs.map((s) => <option key={s.id} value={s.id}>{s.nome}</option>)}
            </select>
          </Field>
        </div>
        {sugestao && (
          <div style={{ background: `${t.primary}12`, border: `1px solid ${t.primary}55`, borderRadius: 9, padding: "7px 10px", marginBottom: 10, fontSize: 12 }}>
            <Lightbulb size={13} color={t.primary} style={{ display: "inline", marginRight: 5 }} />
            Sugestão do analisador: <strong>{sugestao.parcelas}x</strong>{cartaoSug ? <> no cartão <strong>{cartaoSug.nome}</strong></> : null}, começando no mês que vem.
          </div>
        )}
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
          <span style={{ fontSize: 12.5 }}>{valor > 0 ? (nParcelas > 1 ? <>Vai gerar <strong>{nParcelas} despesas</strong> de <strong className="mono">{fmtBRL(valor / nParcelas)}</strong> em Transações</> : <>Vai gerar <strong>1 despesa</strong> de <strong className="mono">{fmtBRL(valor)}</strong> em Transações</>) : <span style={{ color: t.textMuted }}>Informe o valor.</span>}</span>
          {origemTipo === "conta" && (
            <label style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12.5, fontWeight: 600, cursor: "pointer" }}>
              <input type="checkbox" checked={jaPaga} onChange={(e) => setJaPaga(e.target.checked)} /> {nParcelas > 1 ? "1ª parcela já paga" : "Já foi paga"}
            </label>
          )}
        </div>
      </div>

      <button disabled={!valido} onClick={() => onConfirm({ valor, pagamento: { origemTipo, origemId, parcelas: nParcelas, vencimento, categoriaId: categoriaId || null, subcategoriaId: categoriaId ? (subcategoriaId || null) : null, jaPaga: origemTipo === "conta" && jaPaga } })} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}>
        <Receipt size={15} /> Confirmar compra e lançar despesas
      </button>
      <div style={{ fontSize: 11, color: t.textMuted, textAlign: "center", marginTop: 8 }}>O item passa para "Comprados" com o vínculo das despesas.</div>
    </ModalShell>
  );
}

/* ---------- Painel do analisador ---------- */
function PainelAnalisadorCompras({ t, analise, cartaoSug, onComprar }) {
  const m0 = analise.mesAtual;
  const mesNome = MESES_LONGOS[m0.mes].toLowerCase();
  const cardBase = { background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, boxShadow: t.shadow, padding: 16, marginBottom: 12 };
  const saldoPos = m0.saldo > 0;
  const usadoPct = saldoPos ? Math.min(100 * RESERVA_COMPRAS, (analise.totalAVista / m0.saldo) * 100) : 0;
  const sobraPct = saldoPos ? Math.max(0, 100 * (1 - RESERVA_COMPRAS) - usadoPct) : 0;
  const corPres = (p) => (p >= 0.6 ? "#1BAF7A" : p >= 0.5 ? t.accent : t.danger);
  const mesesEstimados = analise.meses.filter((m) => m.estimado && m.usado > 0);
  const Tag = ({ u }) => <span style={{ fontSize: 10.5, fontWeight: 700, color: u.cor, background: `${u.cor}1A`, padding: "3px 7px", borderRadius: 6, minWidth: 42, textAlign: "center" }}>{u.label}</span>;

  return (
    <div style={{ marginBottom: 14 }}>
      <div style={cardBase}>
        <div style={{ display: "flex", justifyContent: "space-between", gap: 14, flexWrap: "wrap", marginBottom: 12 }}>
          <div><div style={{ fontSize: 11.5, color: t.textMuted }}>Saldo de {mesNome}</div><div className="mono" style={{ fontSize: 20, fontWeight: 700, color: saldoPos ? t.text : t.danger }}>{fmtBRL(m0.saldo)}</div><div style={{ fontSize: 11, color: t.textMuted }}>receitas {fmtBRL(m0.receitas)} − despesas {fmtBRL(m0.despesas)}</div></div>
          <div><div style={{ fontSize: 11.5, color: t.textMuted }}>Reserva protegida (50%)</div><div className="mono" style={{ fontSize: 20, fontWeight: 700, color: t.textMuted }}>{fmtBRL(saldoPos ? m0.saldo * RESERVA_COMPRAS : 0)}</div></div>
          <div><div style={{ fontSize: 11.5, color: t.textMuted }}>Disponível para compras</div><div className="mono" style={{ fontSize: 20, fontWeight: 700, color: "#1BAF7A" }}>{fmtBRL(m0.orcamento)}</div></div>
        </div>
        {saldoPos ? (<>
          <div style={{ display: "flex", height: 16, borderRadius: 8, background: t.surfaceAlt, overflow: "hidden" }}>
            <div style={{ width: "50%", background: `repeating-linear-gradient(45deg, ${t.border}, ${t.border} 4px, ${t.surfaceAlt} 4px, ${t.surfaceAlt} 8px)` }} />
            <div style={{ width: `${usadoPct}%`, background: "#1BAF7A" }} />
            <div style={{ width: `${sobraPct}%`, background: "#1BAF7A33" }} />
          </div>
          <div style={{ display: "flex", fontSize: 11, color: t.textMuted, marginTop: 5, gap: 10, flexWrap: "wrap", justifyContent: "space-between" }}>
            <span>Reserva (preservada)</span>
            <span style={{ color: t.text, fontWeight: 600 }}>Compras sugeridas {fmtBRL(analise.totalAVista)}</span>
            <span>sobra {fmtBRL(m0.orcamento - analise.totalAVista)}</span>
          </div>
        </>) : <div style={{ fontSize: 12.5, color: t.danger }}>O saldo de {mesNome} não está positivo, então nenhuma compra à vista é sugerida agora.</div>}
      </div>

      {analise.aVista.length > 0 && (
        <div style={cardBase}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: 6 }}>
            <div style={{ fontSize: 13.5, fontWeight: 600, display: "flex", alignItems: "center", gap: 7 }}><CheckCircle2 size={16} color="#1BAF7A" /> Cabem em {mesNome}</div>
            <span style={{ fontSize: 12, color: t.textMuted }}>saldo depois: <strong className="mono" style={{ color: t.text }}>{fmtBRL(m0.saldo - analise.totalAVista)}</strong> ({saldoPos ? Math.round(((m0.saldo - analise.totalAVista) / m0.saldo) * 100) : 0}% preservado)</span>
          </div>
          {analise.aVista.map((it) => (
            <div key={it.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0", borderTop: `1px solid ${t.border}`, flexWrap: "wrap" }}>
              <Tag u={urgenciaCompra(it.urgencia)} />
              <span style={{ flex: 1, fontWeight: 600, minWidth: 120 }}>{it.descricao}</span>
              <span className="mono" style={{ fontWeight: 700 }}>{fmtBRL(it.valor)}</span>
              <button onClick={() => onComprar(it, null)} style={{ background: t.primary, color: t.primaryText, border: "none", borderRadius: 8, padding: "5px 11px", fontSize: 11.5, fontWeight: 600 }}>Comprar</button>
            </div>
          ))}
        </div>
      )}

      {analise.parcelar.length > 0 && (
        <div style={cardBase}>
          <div style={{ fontSize: 13.5, fontWeight: 600, display: "flex", alignItems: "center", gap: 7 }}><Flame size={16} color="#D6453D" /> Urgentes: sugestão de parcelamento</div>
          <div style={{ fontSize: 11.5, color: t.textMuted, margin: "2px 0 10px" }}>Menor número de parcelas que mantém 50% do saldo projetado de cada mês</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(240px, 1fr))", gap: 10 }}>
            {analise.parcelar.map((p) => (
              <div key={p.item.id} style={{ border: `1px solid ${t.border}`, borderLeft: "4px solid #D6453D", borderRadius: 12, padding: "11px 12px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", gap: 8 }}><strong>{p.item.descricao}</strong><span className="mono" style={{ fontWeight: 700, whiteSpace: "nowrap" }}>{fmtBRL(p.item.valor)}</span></div>
                <div style={{ marginTop: 7, fontSize: 12.5 }}><span className="mono" style={{ fontWeight: 700, color: t.primary }}>{p.n}x de {fmtBRL(p.parcela)}</span> <span style={{ color: t.textMuted }}>· {listaMesesTexto(p.meses)}</span></div>
                {cartaoSug && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 3 }}>Cartão sugerido: {cartaoSug.nome}</div>}
                <button onClick={() => onComprar(p.item, { parcelas: p.n, cartaoId: cartaoSug?.id })} style={{ marginTop: 9, background: t.primary, color: t.primaryText, border: "none", borderRadius: 8, padding: "5px 11px", fontSize: 11.5, fontWeight: 600 }}>Comprar parcelado</button>
              </div>
            ))}
          </div>
        </div>
      )}

      {analise.adiar.length > 0 && (
        <div style={cardBase}>
          <div style={{ fontSize: 13.5, fontWeight: 600, display: "flex", alignItems: "center", gap: 7, marginBottom: 8 }}><Clock size={16} color={t.accent} /> Melhor adiar</div>
          {analise.adiar.map((a) => (
            <div key={a.item.id} style={{ display: "flex", alignItems: "flex-start", gap: 10, fontSize: 12.5, padding: "5px 0" }}>
              <Tag u={urgenciaCompra(a.item.urgencia)} />
              <span style={{ flex: 1 }}><strong>{a.item.descricao}</strong> <span style={{ color: t.textMuted }}>· {fmtBRL(a.item.valor)} — {a.motivo === "cabeDepois" ? <>não cabe agora. Cabe a partir de <strong style={{ color: t.text }}>{nomeMesCurto(a.cabeEm.mes)}</strong>.</> : a.motivo === "semPlano" ? "urgente, mas nem parcelando em até 12x mantém 50% do saldo dos meses. Considere priorizar ou reduzir o valor." : "não cabe nos próximos 12 meses mantendo 50% do saldo."}</span></span>
            </div>
          ))}
        </div>
      )}

      {analise.meses.length > 1 || analise.totalAVista > 0 ? (
        <div style={cardBase}>
          <div style={{ fontSize: 13.5, fontWeight: 600 }}>Saldo preservado em cada mês</div>
          <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 10 }}>Com todas as sugestões aplicadas · a linha tracejada marca os 50%</div>
          <div style={{ display: "grid", gridTemplateColumns: `repeat(${Math.min(analise.meses.length, 6)}, minmax(0, 1fr))`, gap: 8 }}>
            {analise.meses.slice(0, 12).map((m) => (
              <div key={m.i} style={{ textAlign: "center", minWidth: 0 }}>
                <div style={{ position: "relative", height: 90, background: t.surfaceAlt, borderRadius: 6 }}>
                  <div style={{ position: "absolute", left: 0, right: 0, bottom: 0, height: `${Math.max(0, Math.min(100, m.preservado * 100))}%`, background: corPres(m.preservado), borderRadius: 6 }} />
                  <div style={{ position: "absolute", left: -2, right: -2, top: "50%", borderTop: `1.5px dashed ${t.text}` }} />
                </div>
                <div style={{ fontSize: 12, fontWeight: 700, marginTop: 5 }}>{Math.round(m.preservado * 100)}%</div>
                <div style={{ fontSize: 11, color: t.textMuted }}>{MESES[m.mes]}{m.estimado ? "*" : ""}</div>
                <div className="mono" style={{ fontSize: 10.5, color: t.textMuted }}>{fmtBRL(m.usado).replace(",00", "")}</div>
              </div>
            ))}
          </div>
          <div style={{ fontSize: 11, color: t.textMuted, marginTop: 10, lineHeight: 1.5 }}>
            Nos meses futuros, o saldo projetado usa as receitas e despesas já lançadas (parcelas e recorrentes). Quando um mês ainda não tem receita ou despesa lançada, é usada a média dos 3 meses anteriores
            {mesesEstimados.length > 0 ? <> — <strong>meses marcados com *</strong> usam essa estimativa. Confira se suas despesas fixas desses meses já estão lançadas.</> : "."}
          </div>
        </div>
      ) : null}
    </div>
  );
}

/* ---------- Tela principal ---------- */
const ComprasView = React.memo(function ComprasView({ t, db, onChange }) {
  const itens = db.listaCompras || [];
  const [aba, setAba] = useState("comprar");
  const [filtroUrg, setFiltroUrg] = useState("todas");
  const [modalItem, setModalItem] = useState(null);
  const [modalComprar, setModalComprar] = useState(null); // { item, sugestao }
  const [excluindo, setExcluindo] = useState(null);
  const [verAnalise, setVerAnalise] = useState(false);
  const [gerandoPdf, setGerandoPdf] = useState(false);
  const [erro, setErro] = useState("");

  const abertos = itens.filter((i) => i.status !== "comprado");
  const comprados = itens.filter((i) => i.status === "comprado").sort((a, b) => (b.dataCompra || "").localeCompare(a.dataCompra || ""));
  const totalLista = abertos.reduce((s, i) => s + (Number(i.valor) || 0), 0);
  const totalAlta = abertos.filter((i) => i.urgencia === "alta").reduce((s, i) => s + (Number(i.valor) || 0), 0);
  const qtdAlta = abertos.filter((i) => i.urgencia === "alta").length;
  const analise = useMemo(() => analisarCompras(db, abertos), [db.transacoes, db.listaCompras]); // eslint-disable-line react-hooks/exhaustive-deps
  const m0 = analise.mesAtual;
  const mesNome = MESES_LONGOS[m0.mes].toLowerCase();
  const cartaoSug = ordenarPorNome((db.cartoes || []).filter((c) => c.status === "ativo"), "nome")[0] || null;
  const categorias = db.categorias || [], subcategorias = db.subcategorias || [];
  const cardBase = { background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, boxShadow: t.shadow };

  /* grupos por categoria (da lista filtrada) */
  const visiveis = filtroUrg === "todas" ? abertos : abertos.filter((i) => i.urgencia === filtroUrg);
  const montarGrupos = (lista) => {
    const mapa = new Map();
    lista.forEach((i) => { const k = i.categoriaId || ""; if (!mapa.has(k)) mapa.set(k, []); mapa.get(k).push(i); });
    return Array.from(mapa.entries()).map(([id, its]) => {
      const cat = categorias.find((c) => c.id === id);
      return { id, nome: cat ? cat.nome : "Sem categoria", cor: cat?.cor || "#6B7280", its: its.sort((a, b) => urgenciaCompra(a.urgencia).rank - urgenciaCompra(b.urgencia).rank || (Number(b.valor) || 0) - (Number(a.valor) || 0)), total: its.reduce((s, i) => s + (Number(i.valor) || 0), 0) };
    }).sort((a, b) => b.total - a.total);
  };
  const grupos = montarGrupos(visiveis);
  const gruposTotais = montarGrupos(abertos);

  /* ---------- ações ---------- */
  const salvarItem = (d) => {
    const existente = d.id ? itens.find((i) => i.id === d.id) : null;
    const registro = existente ? { ...existente, ...d } : { ...d, id: uid(), status: "aberto", criadoEm: nowISO() };
    onChange({ ...db, listaCompras: existente ? itens.map((i) => i.id === registro.id ? registro : i) : [...itens, registro] },
      { tipoOperacao: existente ? "edição" : "criação", entidade: "Lista de compras", entidadeId: registro.id, detalhe: `${registro.descricao} — ${fmtBRL(registro.valor)} — urgência ${urgenciaCompra(registro.urgencia).label.toLowerCase()}` });
    setModalItem(null);
  };
  const confirmarCompra = (item, { valor, pagamento }) => {
    const { grupoId, transacoes } = gerarTransacoesCompra(item, pagamento, valor);
    const atualizado = { ...item, status: "comprado", dataCompra: hojeISO(), valorPago: valor, categoriaId: pagamento.categoriaId, subcategoriaId: pagamento.subcategoriaId, pagamento, grupoTransacoes: grupoId };
    onChange({ ...db, listaCompras: itens.map((i) => i.id === item.id ? atualizado : i), transacoes: [...(db.transacoes || []), ...transacoes] },
      { tipoOperacao: "criação", entidade: "Compra", entidadeId: item.id, detalhe: `${item.descricao} — ${fmtBRL(valor)}${pagamento.parcelas > 1 ? ` em ${pagamento.parcelas}x` : ""} — despesa lançada em Transações` });
    setModalComprar(null);
  };
  const excluirItem = (item) => {
    const txs = (db.transacoes || []).filter((tx) => tx.compraId === item.id);
    onChange({ ...db, listaCompras: itens.filter((i) => i.id !== item.id), transacoes: (db.transacoes || []).filter((tx) => tx.compraId !== item.id) },
      { tipoOperacao: "exclusão", entidade: "Lista de compras", entidadeId: item.id, detalhe: `${item.descricao} — ${fmtBRL(item.valor)}${txs.length ? ` (${txs.length} despesa(s) removida(s) de Transações)` : ""}` });
    setExcluindo(null);
  };
  const exportar = async () => {
    setGerandoPdf(true); setErro("");
    try { await gerarPdfListaCompras({ db, itens: abertos }); }
    catch (e) { console.error(e); setErro("Não foi possível gerar o PDF. Tente novamente."); }
    finally { setGerandoPdf(false); }
  };
  const UrgTag = ({ id }) => { const u = urgenciaCompra(id); return <span style={{ fontSize: 11, fontWeight: 700, color: u.cor, background: `${u.cor}1A`, padding: "3px 8px", borderRadius: 6, minWidth: 54, textAlign: "center", display: "inline-block" }}>{u.label}</span>; };
  const txExcluindo = excluindo ? (db.transacoes || []).filter((tx) => tx.compraId === excluindo.id).length : 0;

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12, flexWrap: "wrap", marginBottom: 14 }}>
        <div>
          <div className="display" style={{ fontSize: 18, fontWeight: 700, display: "flex", alignItems: "center", gap: 8 }}><ShoppingCart size={19} color={t.primary} /> Lista de Compras</div>
          <div style={{ fontSize: 12.5, color: t.textMuted, marginTop: 2 }}>Planeje o que quer comprar e deixe o analisador sugerir o melhor momento</div>
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <button disabled={!abertos.length || gerandoPdf} onClick={exportar} style={{ display: "flex", alignItems: "center", gap: 6, border: `1px solid ${t.border}`, background: t.surface, color: t.text, borderRadius: 10, padding: "9px 14px", fontSize: 13, fontWeight: 600, opacity: abertos.length ? 1 : 0.5 }}><Printer size={14} /> {gerandoPdf ? "Gerando…" : "Exportar PDF"}</button>
          <button onClick={() => setModalItem({})} style={btnPrimary(t)}><Plus size={15} /> Nova compra</button>
        </div>
      </div>
      {erro && <p style={{ fontSize: 11.5, color: t.danger, marginBottom: 8 }}>{erro}</p>}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(170px, 1fr))", gap: 12, marginBottom: 12 }}>
        <div style={{ ...cardBase, padding: "14px 16px", borderTop: `3px solid ${t.text}` }}><div style={{ fontSize: 12, color: t.textMuted, marginBottom: 6 }}>Total da lista</div><div className="mono" style={{ fontSize: 21, fontWeight: 700 }}>{fmtBRL(totalLista)}</div><div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 4 }}>{abertos.length} {abertos.length === 1 ? "item a comprar" : "itens a comprar"}</div></div>
        <div style={{ ...cardBase, padding: "14px 16px", borderTop: "3px solid #D6453D" }}><div style={{ fontSize: 12, color: t.textMuted, marginBottom: 6 }}>Urgência alta</div><div className="mono" style={{ fontSize: 21, fontWeight: 700, color: "#D6453D" }}>{fmtBRL(totalAlta)}</div><div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 4 }}>{qtdAlta} {qtdAlta === 1 ? "item" : "itens"}</div></div>
        <div style={{ ...cardBase, padding: "14px 16px", borderTop: `3px solid ${t.primary}` }}><div style={{ fontSize: 12, color: t.textMuted, marginBottom: 6 }}>Saldo de {mesNome}</div><div className="mono" style={{ fontSize: 21, fontWeight: 700, color: m0.saldo < 0 ? t.danger : t.text }}>{fmtBRL(m0.saldo)}</div><div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 4 }}>receitas − despesas do mês</div></div>
        <div style={{ ...cardBase, padding: "14px 16px", borderTop: "3px solid #1BAF7A" }}><div style={{ fontSize: 12, color: t.textMuted, marginBottom: 6 }}>Pode gastar no mês</div><div className="mono" style={{ fontSize: 21, fontWeight: 700, color: "#1BAF7A" }}>{fmtBRL(m0.orcamento)}</div><div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 4 }}>preservando 50% do saldo</div></div>
      </div>

      {abertos.length > 0 && (
        <div style={{ ...cardBase, padding: 16, marginBottom: 12 }}>
          <div className="display" style={{ fontSize: 14, fontWeight: 600, marginBottom: 10 }}>Total por categoria</div>
          <div style={{ display: "flex", flexDirection: "column", gap: 9 }}>
            {gruposTotais.map((g) => {
              const pct = totalLista > 0 ? (g.total / totalLista) * 100 : 0;
              return (
                <div key={g.id || "sem"} style={{ display: "grid", gridTemplateColumns: "minmax(90px, 130px) minmax(0,1fr) 100px 40px", gap: 10, alignItems: "center", fontSize: 12.5 }}>
                  <span style={{ fontWeight: 600, display: "flex", alignItems: "center", gap: 6, minWidth: 0 }}><span style={{ width: 9, height: 9, borderRadius: "50%", background: g.cor, flexShrink: 0 }} /><span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{g.nome}</span></span>
                  <div style={{ height: 8, borderRadius: 4, background: t.surfaceAlt }}><div style={{ width: `${pct}%`, height: "100%", borderRadius: 4, background: g.cor }} /></div>
                  <span className="mono" style={{ fontWeight: 700, textAlign: "right" }}>{fmtBRL(g.total)}</span>
                  <span style={{ color: t.textMuted, textAlign: "right" }}>{Math.round(pct)}%</span>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {abertos.length > 0 && (
        <div style={{ background: `${t.primary}12`, border: `1px solid ${t.primary}55`, borderRadius: 12, padding: "10px 14px", marginBottom: 12, display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <Lightbulb size={18} color={t.primary} />
          <div style={{ flex: 1, minWidth: 200, fontSize: 12.5 }}>
            <strong>Analisador de compras:</strong>{" "}
            {analise.aVista.length > 0 ? `${analise.aVista.length} ${analise.aVista.length === 1 ? "item cabe" : "itens cabem"} em ${mesNome}` : `nenhum item cabe à vista em ${mesNome}`}
            {analise.parcelar.length > 0 ? ` e ${analise.parcelar.length} ${analise.parcelar.length === 1 ? "urgente pode ser parcelado" : "urgentes podem ser parcelados"}` : ""}.
          </div>
          <button onClick={() => setVerAnalise((v) => !v)} style={{ background: t.primary, color: t.primaryText, border: "none", borderRadius: 9, padding: "6px 12px", fontWeight: 600, fontSize: 12 }}>{verAnalise ? "Ocultar sugestões" : "Ver sugestões"}</button>
        </div>
      )}
      {verAnalise && abertos.length > 0 && <PainelAnalisadorCompras t={t} analise={analise} cartaoSug={cartaoSug} onComprar={(item, sugestao) => setModalComprar({ item, sugestao })} />}

      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, flexWrap: "wrap", marginBottom: 10 }}>
        <div style={{ display: "flex", gap: 4, borderBottom: `1px solid ${t.border}` }}>
          {[["comprar", `A comprar (${abertos.length})`], ["comprados", `Comprados (${comprados.length})`]].map(([id, label]) => (
            <button key={id} onClick={() => setAba(id)} style={{ padding: "8px 14px", background: "none", border: "none", borderBottom: `2px solid ${aba === id ? t.primary : "transparent"}`, color: aba === id ? t.primary : t.textMuted, fontWeight: 700, fontSize: 12.5, marginBottom: -1 }}>{label}</button>
          ))}
        </div>
        {aba === "comprar" && (
          <div style={{ display: "flex", gap: 6 }}>
            {[["todas", "Todas"], ...[...URGENCIAS_COMPRA].map((u) => [u.id, u.label])].map(([id, label]) => (
              <button key={id} onClick={() => setFiltroUrg(id)} style={{ padding: "5px 11px", borderRadius: 8, border: `1px solid ${filtroUrg === id ? t.primary : t.border}`, background: filtroUrg === id ? `${t.primary}18` : "transparent", color: filtroUrg === id ? t.primary : t.text, fontWeight: 600, fontSize: 12 }}>{label}</button>
            ))}
          </div>
        )}
      </div>

      {aba === "comprar" ? (
        abertos.length === 0 ? <EmptyState t={t} text="Sua lista está vazia. Clique em “Nova compra” para planejar o que quer comprar." />
        : grupos.length === 0 ? <EmptyState t={t} text="Nenhum item com essa urgência." />
        : (
          <div style={{ ...cardBase, overflow: "hidden" }}>
            {grupos.map((g) => (
              <div key={g.id || "sem"}>
                <div style={{ background: t.surfaceAlt, padding: "9px 14px", display: "flex", justifyContent: "space-between", fontWeight: 700, borderLeft: `4px solid ${g.cor}` }}>
                  <span>{g.nome} <span style={{ fontWeight: 500, color: t.textMuted, fontSize: 12 }}>· {g.its.length} {g.its.length === 1 ? "item" : "itens"}</span></span>
                  <span className="mono">{fmtBRL(g.total)}</span>
                </div>
                {g.its.map((i) => {
                  const sub = subcategorias.find((s) => s.id === i.subcategoriaId);
                  return (
                    <div key={i.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 14px", borderBottom: `1px solid ${t.border}`, flexWrap: "wrap" }}>
                      <div style={{ flex: 1, minWidth: 150 }}><div style={{ fontWeight: 600 }}>{i.descricao}</div><div style={{ fontSize: 11, color: t.textMuted }}>{sub ? sub.nome : "—"}</div></div>
                      <UrgTag id={i.urgencia} />
                      <span className="mono" style={{ fontWeight: 700, minWidth: 96, textAlign: "right" }}>{fmtBRL(i.valor)}</span>
                      <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                        <button onClick={() => setModalComprar({ item: i, sugestao: null })} style={{ display: "flex", alignItems: "center", gap: 5, background: t.primary, color: t.primaryText, border: "none", borderRadius: 8, padding: "6px 11px", fontSize: 11.5, fontWeight: 600 }}><ShoppingCart size={12} /> Comprar</button>
                        <IconBtn t={t} title="Editar" onClick={() => setModalItem({ dado: i })}><Pencil size={13} /></IconBtn>
                        <IconBtn t={t} title="Excluir" onClick={() => setExcluindo(i)} danger><Trash2 size={13} /></IconBtn>
                      </div>
                    </div>
                  );
                })}
              </div>
            ))}
            <div style={{ padding: "11px 14px", display: "flex", justifyContent: "space-between", fontWeight: 700, borderTop: `2px solid ${t.text}` }}>
              <span>{filtroUrg === "todas" ? "TOTAL DA LISTA" : "TOTAL DO FILTRO"}</span>
              <span className="mono" style={{ color: t.danger }}>{fmtBRL(visiveis.reduce((s, i) => s + (Number(i.valor) || 0), 0))}</span>
            </div>
          </div>
        )
      ) : (
        comprados.length === 0 ? <EmptyState t={t} text="Nenhuma compra concluída ainda. Use o botão “Comprar” em um item da lista." />
        : (
          <div style={{ ...cardBase, overflow: "hidden" }}>
            {comprados.map((i) => {
              const cat = categorias.find((c) => c.id === i.categoriaId);
              const pgNome = nomeOrigemPagamento(db, i.pagamento);
              const parcelas = Number(i.pagamento?.parcelas) || 1;
              return (
                <div key={i.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 14px", borderBottom: `1px solid ${t.border}`, flexWrap: "wrap" }}>
                  <CheckCircle2 size={16} color="#1BAF7A" />
                  <div style={{ flex: 1, minWidth: 150 }}>
                    <div style={{ fontWeight: 600 }}>{i.descricao}</div>
                    <div style={{ fontSize: 11, color: t.textMuted }}>{cat ? cat.nome : "Sem categoria"} · comprado em {dataBR(i.dataCompra)}{pgNome ? ` · ${pgNome}` : ""}{parcelas > 1 ? ` · ${parcelas}x` : ""}</div>
                  </div>
                  <span className="mono" style={{ fontWeight: 700 }}>{fmtBRL(i.valorPago ?? i.valor)}</span>
                  <IconBtn t={t} title="Excluir" onClick={() => setExcluindo(i)} danger><Trash2 size={13} /></IconBtn>
                </div>
              );
            })}
          </div>
        )
      )}

      {modalItem && <ModalItemCompra t={t} db={db} dado={modalItem.dado} onClose={() => setModalItem(null)} onSave={salvarItem} />}
      {modalComprar && <ModalComprarItem t={t} db={db} item={modalComprar.item} sugestao={modalComprar.sugestao} onClose={() => setModalComprar(null)} onConfirm={(d) => confirmarCompra(modalComprar.item, d)} />}
      {excluindo && (
        <ModalConfirmarExclusao
          t={t} titulo="Excluir item"
          mensagem={`Excluir "${excluindo.descricao}" (${fmtBRL(excluindo.valorPago ?? excluindo.valor)})?${txExcluindo ? ` As ${txExcluindo} despesa(s) geradas em Transações também serão removidas (inclusive as já pagas).` : ""}`}
          textoConfirmar="Excluir" iconeConfirmar={Trash2}
          onClose={() => setExcluindo(null)}
          onConfirmar={() => excluirItem(excluindo)}
        />
      )}
    </div>
  );
});

const VeiculosView = React.memo(function VeiculosView({ t, db, onChange, veiculoInicialId }) {
  const [modalVeiculo, setModalVeiculo] = useState(null); // {} novo | {dado} editar
  const [veiculoAbertoId, setVeiculoAbertoId] = useState(veiculoInicialId || null);
  useEffect(() => { if (veiculoInicialId) setVeiculoAbertoId(veiculoInicialId); }, [veiculoInicialId]);
  const [osAberta, setOsAberta] = useState(null); // { dado } | { novo: true, tipo }

  const veiculos = db.veiculos || [];
  const ordens = db.ordensServico || [];
  const abastecimentos = db.abastecimentos || [];
  const veiculoAberto = veiculos.find((v) => v.id === veiculoAbertoId);

  const salvarVeiculo = (dados) => {
    let next = { ...db };
    if (dados.id) {
      next.veiculos = veiculos.map((v) => v.id === dados.id ? { ...v, ...dados } : v);
      onChange(next, { tipoOperacao: "edição", entidade: "Veículo", entidadeId: dados.id, detalhe: dados.nome });
    } else {
      const novo = { ...dados, id: uid(), status: "ativo", criadoEm: nowISO() };
      next.veiculos = [...veiculos, novo];
      onChange(next, { tipoOperacao: "criação", entidade: "Veículo", entidadeId: novo.id, detalhe: novo.nome });
    }
    setModalVeiculo(null);
  };

  const alternarStatusVeiculo = (v) => {
    const novoStatus = v.status === "ativo" ? "inativo" : "ativo";
    onChange({ ...db, veiculos: veiculos.map((x) => x.id === v.id ? { ...x, status: novoStatus } : x) }, { tipoOperacao: "edição", entidade: "Veículo", entidadeId: v.id, detalhe: `${v.nome} → ${novoStatus}` });
  };

  /* Salva a OS (rascunho) e, se pedido, já lança as despesas em Transações */
  const salvarOS = (os, lancar) => {
    const existente = ordens.find((o) => o.id === os.id);
    const numero = existente ? existente.numero : ordens.reduce((m, o) => Math.max(m, Number(o.numero) || 0), 0) + 1;
    let registro = { ...existente, ...os, id: existente?.id || os.id || uid(), numero, criadoEm: existente?.criadoEm || nowISO(), status: existente?.status || "aberta" };
    let next = { ...db };
    let detalhe = `${fmtNumeroOS(numero)} — ${fmtBRL(totalOS(registro))}`;
    if (lancar && registro.semFinanceiro) {
      // OS só para registro: fica no histórico do veículo, mas NÃO gera despesa em Transações
      registro = { ...registro, status: "registrada", registradaEm: nowISO() };
      detalhe += " registrada sem gerar contas a pagar";
    } else if (lancar) {
      const veiculo = veiculos.find((v) => v.id === registro.veiculoId);
      const { grupoId, transacoes } = gerarTransacoesOS(registro, veiculo);
      registro = { ...registro, status: "lancada", grupoTransacoes: grupoId, lancadaEm: nowISO() };
      next.transacoes = [...(db.transacoes || []), ...transacoes];
      const parcelas = transacoes.length;
      detalhe += parcelas > 1 ? ` lançada em ${parcelas}x` : " lançada";
    }
    next.ordensServico = existente ? ordens.map((o) => o.id === registro.id ? registro : o) : [...ordens, registro];
    onChange(next, { tipoOperacao: existente ? "edição" : "criação", entidade: "Ordem de Serviço", entidadeId: registro.id, detalhe });
    setOsAberta(null);
  };

  /* Depois de lançada, a OS ainda pode ter a oficina/fornecedor e o tipo (Manutenção ⇄ Acessório) corrigidos:
     atualiza a OS e a descrição das despesas ligadas a ela. Só reescreve a descrição que ainda está no padrão
     gerado pelo sistema (não mexe em descrição editada à mão). */
  const aplicarCamposOS = (osId, campos, detalheBase) => {
    const os = ordens.find((o) => o.id === osId);
    if (!os) return;
    const veiculo = veiculos.find((v) => v.id === os.veiculoId);
    const nova = { ...os, ...campos };
    const padroes = new Set();
    [os.oficina || "", ""].forEach((of) => TIPOS_OS.forEach((tp) => padroes.add(descricaoBaseOS({ ...os, oficina: of, tipo: tp }, veiculo))));
    const novaBase = descricaoBaseOS(nova, veiculo);
    let alteradas = 0;
    const transacoes = (db.transacoes || []).map((tx) => {
      if (tx.osId !== osId) return tx;
      const m = /\s*(\(\d+\/\d+\))\s*$/.exec(String(tx.descricao || ""));
      if (!padroes.has(baseDescricaoTx(tx.descricao))) return tx;
      alteradas++;
      return { ...tx, descricao: m ? `${novaBase} ${m[1]}` : novaBase };
    });
    onChange({ ...db, transacoes, ordensServico: ordens.map((o) => o.id === osId ? nova : o) }, { tipoOperacao: "edição", entidade: "Ordem de Serviço", entidadeId: osId, detalhe: `${fmtNumeroOS(os.numero)} — ${detalheBase}${alteradas ? ` (${alteradas} despesa(s) atualizada(s))` : ""}` });
    setOsAberta((cur) => cur?.dado?.id === osId ? { ...cur, dado: { ...cur.dado, ...campos } } : cur);
  };
  const atualizarOficinaOS = (osId, oficinaNova) => {
    const novoTxt = String(oficinaNova || "").trim();
    aplicarCamposOS(osId, { oficina: novoTxt }, `oficina/fornecedor: ${novoTxt || "(vazio)"}`);
  };
  /* Muda uma OS entre Manutenção e Acessório (também vale para OS já lançada) */
  const moverTipoOS = (os, novoTipo) => aplicarCamposOS(os.id, { tipo: novoTipo }, `movida de ${os.tipo} para ${novoTipo}`);

  /* Anexos de uma OS já salva são gravados na hora (mesmo em OS lançada/cancelada, que não é mais editável) */
  const atualizarAnexosOS = (osId, anexos, mudanca) => {
    const os = ordens.find((o) => o.id === osId);
    if (!os) return;
    const next = { ...db, ordensServico: ordens.map((o) => o.id === osId ? { ...o, anexos } : o) };
    const qtd = mudanca?.adicionados?.length || mudanca?.removidos?.length || 0;
    onChange(next, { tipoOperacao: "edição", entidade: "Ordem de Serviço", entidadeId: osId, detalhe: `${fmtNumeroOS(os.numero)} — ${mudanca?.adicionados ? `${qtd} anexo(s) incluído(s)` : `${qtd} anexo(s) removido(s)`}` });
    setOsAberta((cur) => cur?.dado?.id === osId ? { ...cur, dado: { ...cur.dado, anexos } } : cur);
  };

  /* Lembretes marcados numa OS já salva (inclusive lançada) são gravados na hora */
  const atualizarLembretesOS = (osId, lembretesRealizados) => {
    const os = ordens.find((o) => o.id === osId);
    if (!os) return;
    const veiculo = veiculos.find((v) => v.id === os.veiculoId);
    const nomes = (veiculo?.lembretes || []).filter((l) => lembretesRealizados.includes(l.id)).map((l) => l.nome).join(", ");
    onChange({ ...db, ordensServico: ordens.map((o) => o.id === osId ? { ...o, lembretesRealizados } : o) }, { tipoOperacao: "edição", entidade: "Ordem de Serviço", entidadeId: osId, detalhe: `${fmtNumeroOS(os.numero)} — manutenções realizadas: ${nomes || "nenhuma"}` });
    setOsAberta((cur) => cur?.dado?.id === osId ? { ...cur, dado: { ...cur.dado, lembretesRealizados } } : cur);
  };

  /* ---------- Lembretes de manutenção e leituras de km ---------- */
  const atualizarVeiculo = (veiculoId, mudar, detalhe) => {
    const v = veiculos.find((x) => x.id === veiculoId);
    if (!v) return;
    onChange({ ...db, veiculos: veiculos.map((x) => x.id === veiculoId ? mudar(x) : x) }, { tipoOperacao: "edição", entidade: "Veículo", entidadeId: veiculoId, detalhe: `${v.nome} — ${detalhe}` });
  };
  const salvarLembrete = (veiculoId, lembrete) => {
    const existe = !!lembrete.id;
    const registro = existe ? lembrete : { ...lembrete, id: uid(), ativo: true, criadoEm: nowISO() };
    atualizarVeiculo(veiculoId, (v) => ({ ...v, lembretes: existe ? (v.lembretes || []).map((l) => l.id === registro.id ? { ...l, ...registro } : l) : [...(v.lembretes || []), registro] }),
      `lembrete ${existe ? "editado" : "criado"}: ${registro.nome} a cada ${[Number(registro.intervaloKm) > 0 && fmtKm(registro.intervaloKm), Number(registro.intervaloMeses) > 0 && `${registro.intervaloMeses} meses`].filter(Boolean).join(" ou ")}`);
  };
  const removerLembrete = (veiculoId, lembrete) => {
    atualizarVeiculo(veiculoId, (v) => ({ ...v, lembretes: (v.lembretes || []).filter((l) => l.id !== lembrete.id) }), `lembrete removido: ${lembrete.nome}`);
  };
  const registrarLeituraKm = (veiculoId, leitura) => {
    atualizarVeiculo(veiculoId, (v) => ({ ...v, leiturasKm: [...(v.leiturasKm || []), { ...leitura, id: uid(), criadoEm: nowISO() }] }), `km atualizado para ${fmtKm(leitura.km)}`);
  };

  /* Cancela a OS: despesas ainda pendentes geradas por ela são canceladas; as já pagas ficam como estão */
  /* Exclui a OS de vez: some da lista do veículo, as despesas geradas por ela saem de Transações
     (inclusive parcelas já pagas) e os anexos são apagados do armazenamento. Fica registrado na Auditoria. */
  const excluirOS = (os) => {
    const txDaOS = (db.transacoes || []).filter((tx) => tx.osId === os.id);
    const next = {
      ...db,
      ordensServico: ordens.filter((o) => o.id !== os.id),
      transacoes: (db.transacoes || []).filter((tx) => tx.osId !== os.id)
    };
    if (os.anexos?.length && anexosStorage.disponivel()) anexosStorage.remover(os.anexos).catch(() => {});
    const veiculo = veiculos.find((v) => v.id === os.veiculoId);
    onChange(next, { tipoOperacao: "exclusão", entidade: "Ordem de Serviço", entidadeId: os.id, detalhe: `${fmtNumeroOS(os.numero)} — ${veiculo?.nome || ""} — ${fmtBRL(totalOS(os))}${txDaOS.length ? ` (${txDaOS.length} despesa(s) removida(s) de Transações)` : ""}` });
    setOsAberta(null);
  };

  const cancelarOS = (os) => {
    const next = {
      ...db,
      ordensServico: ordens.map((o) => o.id === os.id ? { ...o, status: "cancelada" } : o),
      transacoes: (db.transacoes || []).map((tx) => tx.osId === os.id && tx.status === "pendente" ? { ...tx, status: "cancelado" } : tx)
    };
    onChange(next, { tipoOperacao: "edição", entidade: "Ordem de Serviço", entidadeId: os.id, detalhe: `${fmtNumeroOS(os.numero)} cancelada` });
    setOsAberta(null);
  };

  /* ---------- Abastecimentos ---------- */
  const salvarAbastecimento = (dados) => {
    const existente = dados.id ? abastecimentos.find((a) => a.id === dados.id) : null;
    let registro = existente ? { ...existente, ...dados } : { ...dados, id: uid(), criadoEm: nowISO() };
    const v = veiculos.find((x) => x.id === registro.veiculoId);
    let next = { ...db };
    let extra = "";
    if (!registro.grupoTransacoes) {
      if (registro.gerarDespesa) {
        const { grupoId, transacoes } = gerarTransacoesAbastecimento(registro, v);
        registro = { ...registro, grupoTransacoes: grupoId };
        next.transacoes = [...(db.transacoes || []), ...transacoes];
        extra = transacoes.length > 1 ? ` — despesa lançada em ${transacoes.length}x` : " — despesa lançada";
      } else {
        extra = " — só registro, sem despesa em Transações";
      }
    }
    next.abastecimentos = existente ? abastecimentos.map((a) => a.id === registro.id ? registro : a) : [...abastecimentos, registro];
    onChange(next, { tipoOperacao: existente ? "edição" : "criação", entidade: "Abastecimento", entidadeId: registro.id, detalhe: `${v?.nome || ""} — ${registro.combustivel} — ${fmtBRL(registro.valorTotal)} (${fmtLitros(registro.litros)}) a ${fmtKm(registro.km)}${extra}` });
  };
  const excluirAbastecimento = (ab) => {
    const v = veiculos.find((x) => x.id === ab.veiculoId);
    const txDoAb = (db.transacoes || []).filter((tx) => tx.abastecimentoId === ab.id);
    const next = { ...db, abastecimentos: abastecimentos.filter((a) => a.id !== ab.id), transacoes: (db.transacoes || []).filter((tx) => tx.abastecimentoId !== ab.id) };
    onChange(next, { tipoOperacao: "exclusão", entidade: "Abastecimento", entidadeId: ab.id, detalhe: `${v?.nome || ""} — ${ab.combustivel} — ${fmtBRL(ab.valorTotal)} em ${dataBR(ab.data)}${txDoAb.length ? ` (${txDoAb.length} despesa(s) removida(s) de Transações)` : ""}` });
  };

  const resumoVeiculo = (v) => {
    const doVeiculo = ordens.filter((o) => o.veiculoId === v.id && o.status !== "cancelada");
    const soma = (tipo) => doVeiculo.filter((o) => o.tipo === tipo && (o.status === "lancada" || o.status === "registrada")).reduce((s, o) => s + totalOS(o), 0);
    const ultima = [...doVeiculo].sort((a, b) => (b.data || "").localeCompare(a.data || ""))[0];
    const abastecimento = abastecimentos.filter((a) => a.veiculoId === v.id).reduce((s, a) => s + (Number(a.valorTotal) || 0), 0);
    return { manutencao: soma("Manutenção"), acessorios: soma("Acessório"), documentos: soma("Documento"), abastecimento, abertas: doVeiculo.filter((o) => o.status === "aberta").length, qtd: doVeiculo.length, ultima };
  };

  const modais = (
    <>
      {modalVeiculo && <ModalVeiculo t={t} db={db} dado={modalVeiculo.dado} onClose={() => setModalVeiculo(null)} onSave={salvarVeiculo} />}
      {osAberta && (
        <ModalOrdemServico
          t={t} db={db}
          dado={osAberta.dado}
          veiculoIdInicial={osAberta.veiculoId}
          tipoInicial={osAberta.tipo}
          proximoNumero={ordens.reduce((m, o) => Math.max(m, Number(o.numero) || 0), 0) + 1}
          onClose={() => setOsAberta(null)}
          onSalvar={salvarOS}
          onCancelarOS={cancelarOS}
          onExcluirOS={excluirOS}
          onAtualizarAnexos={atualizarAnexosOS}
          onAtualizarLembretes={atualizarLembretesOS}
          onAtualizarOficina={atualizarOficinaOS}
          onMoverTipoOS={moverTipoOS}
        />
      )}
    </>
  );

  if (veiculoAberto) {
    return (
      <>
        <VeiculoDetalhe
          t={t} db={db} veiculo={veiculoAberto} resumo={resumoVeiculo(veiculoAberto)}
          onVoltar={() => setVeiculoAbertoId(null)}
          onEditar={() => setModalVeiculo({ dado: veiculoAberto })}
          onAlternarStatus={() => alternarStatusVeiculo(veiculoAberto)}
          onNovaOS={(tipo) => setOsAberta({ veiculoId: veiculoAberto.id, tipo })}
          onAbrirOS={(os) => setOsAberta({ dado: os })}
          onMoverTipoOS={moverTipoOS}
          onSalvarLembrete={(l) => salvarLembrete(veiculoAberto.id, l)}
          onRemoverLembrete={(l) => removerLembrete(veiculoAberto.id, l)}
          onRegistrarKm={(leitura) => registrarLeituraKm(veiculoAberto.id, leitura)}
          onSalvarAbastecimento={salvarAbastecimento}
          onExcluirAbastecimento={excluirAbastecimento}
        />
        {modais}
      </>
    );
  }

  const ativos = veiculos.filter((v) => v.status !== "inativo");
  const abertasTotal = ordens.filter((o) => o.status === "aberta").length;

  return (
    <div>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 16, flexWrap: "wrap", gap: 12 }}>
        <div>
          <div className="display" style={{ fontSize: 18, fontWeight: 700 }}>Painel de veículos</div>
          <div style={{ fontSize: 12.5, color: t.textMuted, marginTop: 2 }}>
            Despesas, consumo e custo por km · {ativos.length} veículo{ativos.length === 1 ? "" : "s"} ativo{ativos.length === 1 ? "" : "s"}
            {abertasTotal > 0 && <span style={{ color: t.accent, fontWeight: 600 }}> · {abertasTotal} OS aberta{abertasTotal === 1 ? "" : "s"}</span>}
          </div>
        </div>
        <button onClick={() => setModalVeiculo({})} style={btnPrimary(t)}><Plus size={15} /> Novo Veículo</button>
      </div>

      {veiculos.length > 0 && <PainelVeiculos t={t} db={db} />}
      {veiculos.length > 0 && <div className="display" style={{ fontSize: 14.5, fontWeight: 600, marginBottom: 10 }}>Meus veículos</div>}

      {veiculos.length === 0 ? (
        <EmptyState t={t} text="Nenhum veículo cadastrado ainda. Clique em “Novo Veículo” para começar a controlar manutenções e documentos." />
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(260px, 1fr))", gap: 14 }}>
          {veiculos.map((v) => {
            const r = resumoVeiculo(v);
            const hex = corVeiculoHex(v.cor);
            return (
              <button key={v.id} onClick={() => setVeiculoAbertoId(v.id)} style={{ textAlign: "left", background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 16, boxShadow: t.shadow, opacity: v.status === "inativo" ? 0.55 : 1, color: t.text, overflow: "hidden" }}>
                {v.imagem && <div style={{ margin: "-16px -16px 14px", aspectRatio: "16 / 9", background: `url("${v.imagem}") center/cover no-repeat`, borderBottom: `1px solid ${t.border}` }} />}
                <div style={{ display: "flex", alignItems: "center", gap: 11, marginBottom: 14 }}>
                  <div style={{ width: 40, height: 40, borderRadius: 10, background: t.surfaceAlt, border: `1px solid ${t.border}`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                    <Car size={19} color={t.primary} />
                  </div>
                  <div style={{ minWidth: 0, flex: 1 }}>
                    <div style={{ fontWeight: 700, fontSize: 14, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{v.nome}</div>
                    <div style={{ fontSize: 11.5, color: t.textMuted, display: "flex", alignItems: "center", gap: 6 }}>
                      {v.ano || "—"}{" "}
                      {v.cor && <>· {hex && <span style={{ width: 9, height: 9, borderRadius: "50%", background: hex, border: `1px solid ${t.border}`, display: "inline-block" }} />}{v.cor}</>}
                    </div>
                  </div>
                  <ChevronRight size={16} color={t.textMuted} />
                </div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 10 }}>
                  <MiniStat t={t} label="Manutenção" valor={fmtBRL(r.manutencao)} />
                  <MiniStat t={t} label="Acessórios" valor={fmtBRL(r.acessorios)} />
                  <MiniStat t={t} label="Documentos" valor={fmtBRL(r.documentos)} />
                  <MiniStat t={t} label="Abastecimento" valor={fmtBRL(r.abastecimento)} />
                </div>
                {(() => {
                  const kmV = kmAtualVeiculo(db, v);
                  const pend = (v.lembretes || []).filter((l) => l.ativo !== false).map((l) => ({ l, st: statusLembrete(db, v, l, kmV) })).filter((x) => x.st.status === "proxima" || x.st.status === "vencida");
                  if (!kmV && !pend.length) return null;
                  const vencida = pend.some((x) => x.st.status === "vencida");
                  return (
                    <div style={{ fontSize: 11, display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8, marginBottom: 8 }}>
                      <span style={{ color: t.textMuted, display: "flex", alignItems: "center", gap: 4 }}><Gauge size={11} />{kmV ? fmtKm(kmV) : "km não informado"}</span>
                      {pend.length > 0 && <span style={{ color: vencida ? t.danger : t.accent, fontWeight: 700, display: "flex", alignItems: "center", gap: 4 }}><Bell size={11} />{pend.length} manutenç{pend.length > 1 ? "ões" : "ão"} {vencida ? "vencida(s)" : "próxima(s)"}</span>}
                    </div>
                  );
                })()}
                <div style={{ fontSize: 11, color: t.textMuted, paddingTop: 8, borderTop: `1px dashed ${t.border}`, display: "flex", justifyContent: "space-between", gap: 8 }}>
                  <span>{r.qtd} OS{r.ultima ? ` · última em ${dataBR(r.ultima.data)}` : ""}</span>
                  {r.abertas > 0 && <span style={{ color: t.accent, fontWeight: 600 }}>{r.abertas} aberta{r.abertas > 1 ? "s" : ""}</span>}
                </div>
              </button>
            );
          })}
        </div>
      )}
      {modais}
    </div>
  );
});

/* Painel "Lembretes de manutenção" dentro do detalhe do veículo */
function PainelLembretes({ t, db, veiculo, onSalvarLembrete, onRemoverLembrete, onRegistrarKm }) {
  const [modalLembrete, setModalLembrete] = useState(null); // {} novo | { dado }
  const [modalKm, setModalKm] = useState(false);
  const [removendoId, setRemovendoId] = useState(null);
  const kmAtual = kmAtualVeiculo(db, veiculo);
  const leitura = ultimaLeituraVeiculo(db, veiculo);
  const lembretes = (veiculo.lembretes || []).map((l) => ({ l, st: statusLembrete(db, veiculo, l, kmAtual) }));
  const ordemStatus = { vencida: 0, proxima: 1, "sem-referencia": 2, ok: 3 };
  lembretes.sort((a, b) => (ordemStatus[a.st.status] - ordemStatus[b.st.status]) || ((b.st.pct - a.st.pct)));

  return (
    <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 16, boxShadow: t.shadow, marginBottom: 16 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, flexWrap: "wrap", marginBottom: 12 }}>
        <div>
          <div style={{ fontSize: 13.5, fontWeight: 700, display: "flex", alignItems: "center", gap: 7 }}><Bell size={15} color={t.primary} /> Lembretes de manutenção</div>
          <div style={{ fontSize: 12, color: t.textMuted, marginTop: 3, display: "flex", alignItems: "center", gap: 5 }}>
            <Gauge size={12} /> Km atual: <strong className="mono" style={{ color: t.text }}>{kmAtual ? fmtKm(kmAtual) : "não informado"}</strong>
            {leitura && <span>· {leitura.origem}{leitura.data ? ` em ${dataBR(leitura.data)}` : ""}</span>}
          </div>
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <button onClick={() => setModalKm(true)} style={btnGhost(t)}><Gauge size={14} /> Atualizar km</button>
          <button onClick={() => setModalLembrete({})} style={btnPrimary(t)}><Plus size={14} /> Lembrete</button>
        </div>
      </div>

      {lembretes.length === 0 ? (
        <div style={{ fontSize: 12.5, color: t.textMuted, padding: "6px 0 2px", lineHeight: 1.5 }}>
          Nenhum lembrete ainda. Crie um (ex.: <strong>Troca de óleo a cada 10.000 km</strong>) e o sistema avisa no Dashboard quando faltar 2.000 km, acompanhando o km das OS e das atualizações manuais.
        </div>
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(250px, 1fr))", gap: 10 }}>
          {lembretes.map(({ l, st }) => {
            const cor = corStatusLembrete(t, st.status);
            return (
              <div key={l.id} style={{ border: `1px solid ${st.status === "ok" || st.status === "sem-referencia" ? t.border : `${cor}70`}`, background: st.status === "vencida" || st.status === "proxima" ? `${cor}0D` : "transparent", borderRadius: 11, padding: "11px 12px", opacity: l.ativo === false ? 0.5 : 1 }}>
                <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 8 }}>
                  <div style={{ minWidth: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 13 }}>{l.nome}</div>
                    <div style={{ fontSize: 11, color: t.textMuted }}>a cada {[Number(l.intervaloKm) > 0 && fmtKm(l.intervaloKm), st.meses > 0 && `${st.meses} ${st.meses === 1 ? "mês" : "meses"}`].filter(Boolean).join(" ou ")} · aviso {[Number(l.intervaloKm) > 0 && `${fmtKm(st.antecedencia)}`, st.meses > 0 && `${st.antecedenciaDias} dias`].filter(Boolean).join(" / ")} antes{l.ativo === false ? " · pausado" : ""}</div>
                  </div>
                  <div style={{ display: "flex", gap: 4, flexShrink: 0 }}>
                    <IconBtn t={t} title="Editar lembrete" onClick={() => setModalLembrete({ dado: l })}><Pencil size={12} /></IconBtn>
                    {removendoId === l.id
                      ? <button onClick={() => { onRemoverLembrete(l); setRemovendoId(null); }} style={{ ...btnGhost(t), padding: "4px 8px", fontSize: 11, color: t.danger, borderColor: t.danger }}>Remover?</button>
                      : <IconBtn t={t} title="Remover lembrete" danger onClick={() => setRemovendoId(l.id)}><Trash2 size={12} /></IconBtn>}
                  </div>
                </div>
                <div style={{ height: 6, borderRadius: 4, background: t.surfaceAlt, border: `1px solid ${t.border}`, overflow: "hidden", margin: "10px 0 6px" }}>
                  <div style={{ width: `${st.pct}%`, height: "100%", background: cor }} />
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", gap: 8, fontSize: 11.5 }}>
                  <span style={{ color: cor, fontWeight: 700 }}>{textoStatusLembrete(st)}</span>
                  <span className="mono" style={{ color: t.textMuted, textAlign: "right" }}>
                    {st.proxima != null && <>próxima: {fmtKm(st.proxima)}</>}
                    {st.proxima != null && st.proximaData && " · "}
                    {st.proximaData && <>até {dataBR(st.proximaData)}</>}
                  </span>
                </div>
                {st.ultima && <div style={{ fontSize: 10.5, color: t.textMuted, marginTop: 3 }}>Última: {fmtKm(st.ultima.km)}{st.ultima.os ? ` · ${fmtNumeroOS(st.ultima.os.numero)} em ${dataBR(st.ultima.data)}` : " · informado no cadastro"}</div>}
                {!st.ultima && st.ultimaData && <div style={{ fontSize: 10.5, color: t.textMuted, marginTop: 3 }}>Última vez: {dataBR(st.ultimaData)}</div>}
              </div>
            );
          })}
        </div>
      )}

      {modalLembrete && <ModalLembrete t={t} dado={modalLembrete.dado} kmAtual={kmAtual} existentes={veiculo.lembretes || []} onClose={() => setModalLembrete(null)} onSave={(l) => { onSalvarLembrete(l); setModalLembrete(null); }} />}
      {modalKm && <ModalLeituraKm t={t} kmAtual={kmAtual} onClose={() => setModalKm(false)} onSave={(leituraNova) => { onRegistrarKm(leituraNova); setModalKm(false); }} />}
    </div>
  );
}

function ModalLembrete({ t, dado, kmAtual, existentes, onClose, onSave }) {
  const [nome, setNome] = useState(dado?.nome || "");
  const [intervaloKm, setIntervaloKm] = useState(dado?.intervaloKm ?? "");
  const [antecedenciaKm, setAntecedenciaKm] = useState(dado?.antecedenciaKm ?? 2000);
  const [kmUltima, setKmUltima] = useState(dado?.kmUltima ?? "");
  const [intervaloMeses, setIntervaloMeses] = useState(dado?.intervaloMeses ?? "");
  const [antecedenciaDias, setAntecedenciaDias] = useState(dado?.antecedenciaDias ?? 30);
  const [dataUltima, setDataUltima] = useState(dado?.dataUltima || "");
  const [ativo, setAtivo] = useState(dado ? dado.ativo !== false : true);
  const sugestoes = LEMBRETES_SUGERIDOS.filter((s) => !existentes.some((e) => normalizarNomeCategoria(e.nome) === normalizarNomeCategoria(s.nome)));
  const valido = nome.trim() && (Number(intervaloKm) > 0 || Number(intervaloMeses) > 0);
  const soDigitos = (v) => String(v).replace(/\D/g, "");
  return (
    <ModalShell t={t} title={dado ? "Editar lembrete" : "Novo lembrete de manutenção"} onClose={onClose} maxWidth={420}>
      {!dado && sugestoes.length > 0 && (
        <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 14 }}>
          {sugestoes.map((s) => (
            <button key={s.nome} type="button" onClick={() => { setNome(s.nome); setIntervaloKm(s.intervaloKm || ""); setIntervaloMeses(s.intervaloMeses || ""); }} style={{ padding: "4px 9px", borderRadius: 7, border: `1px solid ${nome === s.nome ? t.primary : t.border}`, background: nome === s.nome ? `${t.primary}18` : "transparent", color: t.text, fontSize: 11 }}>
              {s.nome} · {[s.intervaloKm > 0 && `${(s.intervaloKm / 1000).toLocaleString("pt-BR")} mil km`, s.intervaloMeses > 0 && `${s.intervaloMeses} m`].filter(Boolean).join(" / ")}
            </button>
          ))}
        </div>
      )}
      <Field label="Manutenção" t={t} icon={<Wrench size={14} />}>
        <input value={nome} onChange={(e) => setNome(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: TROCA DE ÓLEO" autoFocus={!dado} />
      </Field>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
        <Field label="Fazer a cada (km)" t={t} icon={<Repeat size={14} />}>
          <input inputMode="numeric" value={intervaloKm} onChange={(e) => setIntervaloKm(soDigitos(e.target.value))} style={inputStyle(t)} placeholder="10000" />
        </Field>
        <Field label="Avisar antes (km)" t={t} icon={<Bell size={14} />}>
          <input inputMode="numeric" value={antecedenciaKm} onChange={(e) => setAntecedenciaKm(soDigitos(e.target.value))} style={inputStyle(t)} placeholder="2000" />
        </Field>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
        <Field label="…ou a cada (meses)" t={t} icon={<Calendar size={14} />}>
          <input inputMode="numeric" value={intervaloMeses} onChange={(e) => setIntervaloMeses(soDigitos(e.target.value))} style={inputStyle(t)} placeholder="12" />
        </Field>
        <Field label="Avisar antes (dias)" t={t} icon={<Bell size={14} />}>
          <input inputMode="numeric" value={antecedenciaDias} onChange={(e) => setAntecedenciaDias(soDigitos(e.target.value))} style={inputStyle(t)} placeholder="30" />
        </Field>
      </div>
      <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 12px", lineHeight: 1.5 }}>Preencha km, meses ou os dois — avisa pelo que vencer primeiro.</p>
      <Field label="Km da última vez que foi feita (opcional)" t={t} icon={<Gauge size={14} />}>
        <input inputMode="numeric" value={kmUltima} onChange={(e) => setKmUltima(soDigitos(e.target.value))} style={inputStyle(t)} placeholder={kmAtual ? `Ex: ${kmAtual}` : "Ex: 85000"} />
      </Field>
      {Number(intervaloMeses) > 0 && (
        <Field label="Data da última vez que foi feita (opcional)" t={t} icon={<Calendar size={14} />}>
          <input type="date" value={dataUltima} onChange={(e) => setDataUltima(e.target.value)} style={inputStyle(t)} />
        </Field>
      )}
      <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 14px", lineHeight: 1.5 }}>
        Daqui pra frente, basta marcar “{nome.trim() || "esta manutenção"}” na OS em que ela for feita — o km daquela OS passa a ser a nova referência.
        {kmUltima === "" && !dataUltima && " Sem o km/data da última vez, o lembrete só começa a contar a partir da primeira OS marcada."}
      </p>
      {dado && (
        <label style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12.5, fontWeight: 600, cursor: "pointer", marginBottom: 14 }}>
          <input type="checkbox" checked={ativo} onChange={(e) => setAtivo(e.target.checked)} /> Lembrete ativo (desmarque para pausar os avisos)
        </label>
      )}
      <button disabled={!valido} onClick={() => onSave({ ...(dado || {}), nome: nome.trim(), intervaloKm: Number(intervaloKm) || 0, antecedenciaKm: antecedenciaKm === "" ? 2000 : Number(antecedenciaKm), intervaloMeses: Number(intervaloMeses) || 0, antecedenciaDias: antecedenciaDias === "" ? 30 : Number(antecedenciaDias), dataUltima: dataUltima || null, kmUltima: kmUltima === "" ? null : Number(kmUltima), ativo })} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}>
        <Check size={15} /> Salvar lembrete
      </button>
    </ModalShell>
  );
}

function ModalLeituraKm({ t, kmAtual, onClose, onSave }) {
  const [km, setKm] = useState("");
  const [data, setData] = useState(hojeISO());
  const n = Number(km) || 0;
  const menor = n > 0 && n < kmAtual;
  return (
    <ModalShell t={t} title="Atualizar quilometragem" onClose={onClose}>
      <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 12, lineHeight: 1.5 }}>
        Informe o que o hodômetro está marcando agora. Serve pra acompanhar os lembretes entre uma OS e outra.
        {kmAtual > 0 && <> Último km registrado: <strong className="mono" style={{ color: t.text }}>{fmtKm(kmAtual)}</strong>.</>}
      </p>
      <Field label="Km no hodômetro" t={t} icon={<Gauge size={14} />}>
        <input inputMode="numeric" value={km} onChange={(e) => setKm(e.target.value.replace(/\D/g, ""))} style={inputStyle(t)} placeholder={kmAtual ? String(kmAtual) : "0"} autoFocus />
      </Field>
      <Field label="Data da leitura" t={t} icon={<Calendar size={14} />}>
        <input type="date" value={data} onChange={(e) => setData(e.target.value)} style={inputStyle(t)} />
      </Field>
      {menor && <p style={{ fontSize: 11.5, color: t.accent, margin: "-6px 0 12px" }}>Esse valor é menor que o último km registrado ({fmtKm(kmAtual)}) — confira o número.</p>}
      <button disabled={!n || !data} onClick={() => onSave({ km: n, data })} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: n && data ? 1 : 0.6 }}>
        <Check size={15} /> Salvar km
      </button>
    </ModalShell>
  );
}

function VeiculoDetalhe({ t, db, veiculo, resumo, onVoltar, onEditar, onAlternarStatus, onNovaOS, onAbrirOS, onMoverTipoOS, onSalvarLembrete, onRemoverLembrete, onRegistrarKm, onSalvarAbastecimento, onExcluirAbastecimento }) {
  const [aba, setAba] = useState("os"); // 'os' | 'acessorios' | 'abastecimento'
  const [filtroTipo, setFiltroTipo] = useState("todas");
  const [dataIni, setDataIni] = useState("");
  const [dataFim, setDataFim] = useState("");
  const [busca, setBusca] = useState("");
  const hex = corVeiculoHex(veiculo.cor);
  const todasDoVeiculo = (db.ordensServico || []).filter((o) => o.veiculoId === veiculo.id && ((o.tipo === "Acessório") === (aba === "acessorios")));
  // Busca por descrição: procura no nº da OS, itens, descrições dos itens, oficina e observações (sem acento/maiúsculas)
  const termo = normalizarNomeCategoria(busca);
  const textoOS = (o) => normalizarNomeCategoria([fmtNumeroOS(o.numero), o.oficina, o.observacao, ...(o.itens || []).flatMap((i) => [i.item, i.descricao])].join(" "));
  const ordens = todasDoVeiculo
    .filter((o) => filtroTipo === "todas" || o.tipo === filtroTipo)
    .filter((o) => !dataIni || (o.data || "") >= dataIni)
    .filter((o) => !dataFim || (o.data || "") <= dataFim)
    .filter((o) => !termo || textoOS(o).includes(termo))
    .sort((a, b) => (b.data || "").localeCompare(a.data || "") || (b.numero - a.numero));
  const filtrando = filtroTipo !== "todas" || dataIni || dataFim || termo;
  const totalFiltrado = ordens.filter((o) => o.status !== "cancelada").reduce((sm, o) => sm + totalOS(o), 0);
  const limparFiltros = () => { setFiltroTipo("todas"); setDataIni(""); setDataFim(""); setBusca(""); };

  const origemPagamento = (os) => {
    const pg = os.pagamento || {};
    if (!pg.origemId) return "—";
    const nome = pg.origemTipo === "cartao" ? (db.cartoes || []).find((c) => c.id === pg.origemId)?.nome : db.contas.find((c) => c.id === pg.origemId)?.nomeConta;
    const parc = Number(pg.parcelas) > 1 ? ` · ${pg.parcelas}x` : " · à vista";
    return `${nome || "—"}${parc}`;
  };

  return (
    <div>
      <button onClick={onVoltar} style={{ ...btnGhost(t), marginBottom: 14 }}><ChevronLeft size={14} /> Veículos</button>

      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow, marginBottom: 16 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 14, flexWrap: "wrap" }}>
          {veiculo.imagem ? (
            <div style={{ width: 128, aspectRatio: "16 / 9", borderRadius: 10, background: `url("${veiculo.imagem}") center/cover no-repeat`, border: `1px solid ${t.border}`, flexShrink: 0 }} />
          ) : (
            <div style={{ width: 52, height: 52, borderRadius: 12, background: t.surfaceAlt, border: `1px solid ${t.border}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
              <Car size={24} color={t.primary} />
            </div>
          )}
          <div style={{ flex: 1, minWidth: 160 }}>
            <div className="display" style={{ fontSize: 18 }}>{veiculo.nome}</div>
            <div style={{ fontSize: 12.5, color: t.textMuted, display: "flex", alignItems: "center", gap: 6 }}>
              Ano {veiculo.ano || "—"}{" "}
              {veiculo.cor && <>· {hex && <span style={{ width: 10, height: 10, borderRadius: "50%", background: hex, border: `1px solid ${t.border}`, display: "inline-block" }} />}{veiculo.cor}</>}
              {veiculo.status === "inativo" && <span style={{ color: t.danger, fontWeight: 600 }}>· inativo</span>}
            </div>
          </div>
          <div style={{ display: "flex", gap: 6 }}>
            <IconBtn t={t} title="Editar veículo" onClick={onEditar}><Pencil size={13} /></IconBtn>
            <IconBtn t={t} title={veiculo.status === "ativo" ? "Inativar" : "Reativar"} onClick={onAlternarStatus} danger={veiculo.status === "ativo"}><Power size={13} /></IconBtn>
          </div>
        </div>
        <div className="cards-row" style={{ display: "grid", gridTemplateColumns: "repeat(6, minmax(0,1fr))", gap: 12, marginTop: 16, paddingTop: 14, borderTop: `1px solid ${t.border}` }}>
          <MiniStat t={t} label="Total gasto" valor={fmtBRL(resumo.manutencao + resumo.acessorios + resumo.documentos + resumo.abastecimento)} />
          <MiniStat t={t} label="Manutenção" valor={fmtBRL(resumo.manutencao)} />
          <MiniStat t={t} label="Acessórios" valor={fmtBRL(resumo.acessorios)} />
          <MiniStat t={t} label="Documentos" valor={fmtBRL(resumo.documentos)} />
          <MiniStat t={t} label="Abastecimento" valor={fmtBRL(resumo.abastecimento)} />
          <MiniStat t={t} label="OS abertas" valor={resumo.abertas} destaque={resumo.abertas > 0} />
        </div>
      </div>

      <PainelLembretes t={t} db={db} veiculo={veiculo} onSalvarLembrete={onSalvarLembrete} onRemoverLembrete={onRemoverLembrete} onRegistrarKm={onRegistrarKm} />

      <div style={{ display: "flex", gap: 4, marginBottom: 14, borderBottom: `1px solid ${t.border}` }}>
        {[["os", "Manutenção e documentos", Wrench], ["acessorios", "Acessórios", Package], ["abastecimento", "Abastecimento", Fuel]].map(([id, label, Icone]) => (
          <button key={id} onClick={() => { setAba(id); setFiltroTipo("todas"); }} style={{ display: "flex", alignItems: "center", gap: 6, padding: "9px 14px", background: "none", border: "none", borderBottom: `2px solid ${aba === id ? t.primary : "transparent"}`, color: aba === id ? t.primary : t.textMuted, fontWeight: 700, fontSize: 13, marginBottom: -1 }}>
            <Icone size={14} /> {label}
          </button>
        ))}
      </div>

      {aba === "abastecimento" ? (
        <PainelAbastecimentos t={t} db={db} veiculo={veiculo} onSalvar={onSalvarAbastecimento} onExcluir={onExcluirAbastecimento} />
      ) : (
      <>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
        <div style={{ display: "flex", gap: 6 }}>
          {(aba === "acessorios" ? [] : [["todas", "Todas"], ["Manutenção", "Manutenção"], ["Documento", "Documentos"]]).map(([id, label]) => (
            <button key={id} onClick={() => setFiltroTipo(id)} style={{ padding: "7px 12px", borderRadius: 8, border: `1px solid ${filtroTipo === id ? t.primary : t.border}`, background: filtroTipo === id ? `${t.primary}18` : "transparent", color: filtroTipo === id ? t.primary : t.text, fontWeight: 600, fontSize: 12 }}>{label}</button>
          ))}
        </div>
        <button onClick={() => onNovaOS(aba === "acessorios" ? "Acessório" : "Manutenção")} style={btnPrimary(t)}>{aba === "acessorios" ? <Package size={14} /> : <Wrench size={14} />} {aba === "acessorios" ? "Novo acessório" : "Nova OS"}</button>
      </div>

      <div className="os-filtros" style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", background: t.surface, border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 12px", marginBottom: 12 }}>
        <span style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, fontWeight: 600, color: t.textMuted }}><Calendar size={14} /> Período:</span>
        <InputData value={dataIni} onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIni || "").slice(0, 7)) setDataFim(fimDoMesISO(v)); setDataIni(v); }} permitirVazio style={{ ...celInput(t), width: 150 }} />
        <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
        <InputData value={dataFim} onCommit={setDataFim} permitirVazio style={{ ...celInput(t), width: 150 }} />
        <div style={{ flex: 1, minWidth: 200, display: "flex", alignItems: "center", gap: 7, border: `1px solid ${t.border}`, borderRadius: 7, padding: "0 9px", background: t.surface }}>
          <Search size={14} color={t.textMuted} />
          <input value={busca} onChange={(e) => setBusca(e.target.value)} placeholder="Buscar por item, descrição, oficina ou nº da OS…" style={{ ...inputStyle(t), padding: "7px 0", fontSize: 12.5 }} />
        </div>
        {filtrando && <button onClick={limparFiltros} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600 }}><X size={13} /> limpar</button>}
      </div>
      {filtrando && todasDoVeiculo.length > 0 && (
        <div style={{ fontSize: 12, color: t.textMuted, margin: "-4px 0 10px" }}>
          {ordens.length} de {todasDoVeiculo.length} OS · total filtrado <strong className="mono" style={{ color: t.text }}>{fmtBRL(totalFiltrado)}</strong>
        </div>
      )}

      {todasDoVeiculo.length === 0 ? (
        <EmptyState t={t} text={aba === "acessorios" ? "Nenhum acessório ainda. Clique em “Novo acessório” para registrar película, som, alarme, tapetes, câmera de ré…" : "Nenhuma ordem de serviço ainda. Abra uma “Nova OS” para registrar uma manutenção ou um documento (IPVA, licenciamento, seguro, multas…)."} />
      ) : ordens.length === 0 ? (
        <EmptyState t={t} text="Nenhuma OS encontrada com esses filtros. Ajuste o período ou a busca." />
      ) : (
        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, boxShadow: t.shadow, overflowX: "auto" }} className="scrollbar">
          <table style={{ width: "100%", minWidth: 680, borderCollapse: "collapse", fontSize: 13 }}>
            <thead>
              <tr style={{ textAlign: "left", color: t.textMuted }}>
                <th style={{ ...thStyle, padding: "12px 16px" }}>OS</th>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Data</th>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Tipo</th>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Itens</th>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Pagamento</th>
                <th style={{ ...thStyle, padding: "12px 16px", textAlign: "right" }}>Total</th>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Status</th>
              </tr>
            </thead>
            <tbody>
              {ordens.map((os) => {
                const st = STATUS_OS[os.status] || STATUS_OS.aberta;
                const itens = os.itens || [];
                return (
                  <tr key={os.id} onClick={() => onAbrirOS(os)} style={{ cursor: "pointer", opacity: os.status === "cancelada" ? 0.5 : 1 }}>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", fontWeight: 700 }}>{fmtNumeroOS(os.numero)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px" }}>{dataBR(os.data)}</td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px" }}>
                      <span style={{ display: "inline-flex", alignItems: "center", gap: 5 }}>{os.tipo === "Documento" ? <FileText size={12} color={t.textMuted} /> : os.tipo === "Acessório" ? <Package size={12} color={t.textMuted} /> : <Wrench size={12} color={t.textMuted} />}{os.tipo}</span>
                      {onMoverTipoOS && os.tipo !== "Documento" && (
                        <button type="button" title={os.tipo === "Acessório" ? "Mover para Manutenção" : "Mover para Acessórios"} onClick={(e) => { e.stopPropagation(); onMoverTipoOS(os, os.tipo === "Acessório" ? "Manutenção" : "Acessório"); }} style={{ marginLeft: 8, background: "none", border: `1px solid ${t.border}`, borderRadius: 6, padding: "1px 6px", fontSize: 10.5, color: t.textMuted, cursor: "pointer" }}>
                          {os.tipo === "Acessório" ? "→ Manutenção" : "→ Acessórios"}
                        </button>
                      )}
                    </td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px", color: t.textMuted, maxWidth: 260 }}>
                      <div style={{ whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{itens.map((i) => i.item).filter(Boolean).join(", ") || "—"}</div>
                      <div style={{ fontSize: 11, display: "flex", alignItems: "center", gap: 6 }}>{itens.length} item(ns){os.oficina ? ` · ${os.oficina}` : ""}{os.anexos?.length > 0 && <span title="Anexos" style={{ display: "inline-flex", alignItems: "center", gap: 2, color: t.primary, fontWeight: 700 }}><Paperclip size={11} />{os.anexos.length}</span>}</div>
                    </td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px", fontSize: 12 }}>{origemPagamento(os)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", textAlign: "right", fontWeight: 700, color: t.danger }}>{fmtBRL(totalOS(os))}</td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px" }}>
                      <span style={{ fontSize: 11, fontWeight: 700, color: st.cor(t), background: `${st.cor(t)}1A`, padding: "3px 8px", borderRadius: 6 }}>{st.label}</span>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
      </>
      )}
    </div>
  );
}

/* ============================================================
   ABASTECIMENTOS — controle de combustível por veículo
   Cada registro: { id, veiculoId, descricao, combustivel, data, km, litros, valorTotal }
   Consumo calculado entre abastecimentos consecutivos (ordenados por km), assumindo tanque cheio:
   km rodado = km deste abastecimento − km do anterior; litros/valor = os deste abastecimento.
   ============================================================ */
const COMBUSTIVEIS = ["Gasolina", "Álcool"];
const corCombustivel = (t, c) => (c === "Álcool" ? "#1BAF7A" : t.accent);
const fmtLitros = (n) => `${(Number(n) || 0).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} L`;
const fmtDec = (n, casas = 3) => (Number(n) || 0).toLocaleString("pt-BR", { minimumFractionDigits: casas, maximumFractionDigits: casas });

/* Classificação padrão da despesa de abastecimento: categoria do veículo + subcategoria de combustível, se existir */
function classificacaoAbastecimento(db, veiculo) {
  const base = classificacaoVeiculo(db, veiculo);
  if (!base.categoriaId) return { categoriaId: "", subcategoriaId: "" };
  const subs = (db.subcategorias || []).filter((sc) => sc.categoriaId === base.categoriaId && sc.status === "ativo");
  const ehCombustivel = (sc) => /COMBUST|ABASTEC|GASOLINA|ALCOOL|ETANOL/.test(normalizarNomeCategoria(sc.nome));
  const palavras = palavrasNomeVeiculo(veiculo?.nome);
  const candidatas = subs.filter(ehCombustivel);
  const sub = candidatas.find((sc) => palavras.some((p) => normalizarNomeCategoria(sc.nome).includes(p.slice(0, 5)))) || candidatas[0];
  return { categoriaId: base.categoriaId, subcategoriaId: sub?.id || "" };
}

/* Monta as despesas (à vista ou parceladas) geradas por um abastecimento */
function gerarTransacoesAbastecimento(ab, veiculo) {
  const pg = ab.pagamento || {};
  const total = Number(ab.valorTotal) || 0;
  const parcelas = Math.max(1, Number(pg.parcelas) || 1);
  const grupoId = uid();
  const valorParcela = Math.round((total / parcelas) * 100) / 100;
  const base = `ABASTECIMENTO · ${(veiculo?.nome || "VEÍCULO").toUpperCase()} · ${(ab.combustivel || "").toUpperCase()}${ab.descricao ? ` · ${ab.descricao}` : ""}`;
  let acumulado = 0;
  const transacoes = Array.from({ length: parcelas }, (_, i) => {
    const valor = i === parcelas - 1 ? Math.round((total - acumulado) * 100) / 100 : valorParcela;
    acumulado += valorParcela;
    const quitadaAgora = i === 0 && pg.jaPaga;
    return {
      id: uid(), tipo: "Despesa",
      descricao: parcelas > 1 ? `${base} (${i + 1}/${parcelas})` : base,
      valor, data: addMonthsISO(pg.vencimento || ab.data, i),
      origemTipo: pg.origemTipo, origemId: pg.origemId,
      categoriaId: pg.categoriaId || null, subcategoriaId: pg.subcategoriaId || null,
      parcelaAtual: i + 1, parcelaTotal: parcelas, grupoParcelamento: grupoId,
      dataInclusao: null, dataRecebimento: null,
      status: quitadaAgora ? "concluido" : "pendente",
      dataBaixa: quitadaAgora ? hojeISO() : null,
      contaPagamentoId: quitadaAgora && pg.origemTipo === "conta" ? pg.origemId : null,
      abastecimentoId: ab.id, veiculoId: ab.veiculoId
    };
  });
  return { grupoId, transacoes };
}

function trechosConsumo(db, veiculoId) {
  const lista = (db.abastecimentos || [])
    .filter((a) => a.veiculoId === veiculoId)
    .sort((a, b) => (Number(a.km) || 0) - (Number(b.km) || 0) || (a.data || "").localeCompare(b.data || ""));
  const trechos = [];
  for (let i = 1; i < lista.length; i++) {
    const dist = (Number(lista[i].km) || 0) - (Number(lista[i - 1].km) || 0);
    const litros = Number(lista[i].litros) || 0;
    if (dist <= 0 || litros <= 0) continue;
    trechos.push({ id: lista[i].id, data: lista[i].data, combustivel: lista[i].combustivel, dist, litros, valor: Number(lista[i].valorTotal) || 0 });
  }
  return trechos;
}
function somarTrechos(trechos) {
  const dist = trechos.reduce((s, x) => s + x.dist, 0);
  const litros = trechos.reduce((s, x) => s + x.litros, 0);
  const valor = trechos.reduce((s, x) => s + x.valor, 0);
  return {
    dist, litros, valor, qtd: trechos.length,
    lPorKm: dist > 0 ? litros / dist : null,
    kmPorL: litros > 0 ? dist / litros : null,
    rsPorKm: dist > 0 ? valor / dist : null
  };
}
function resumoConsumo(db, veiculoId, ini, fim, combustivel) {
  const trechos = trechosConsumo(db, veiculoId)
    .filter((x) => (!ini || (x.data || "") >= ini) && (!fim || (x.data || "") <= fim) && (combustivel === "todos" || x.combustivel === combustivel));
  return {
    ...somarTrechos(trechos),
    porCombustivel: COMBUSTIVEIS.map((c) => ({ combustivel: c, ...somarTrechos(trechos.filter((x) => x.combustivel === c)) })).filter((x) => x.qtd > 0)
  };
}

/* Aba "Abastecimento" dentro do detalhe do veículo */
function PainelAbastecimentos({ t, db, veiculo, onSalvar, onExcluir }) {
  const [modal, setModal] = useState(null); // {} novo | { dado } editar
  const [excluindo, setExcluindo] = useState(null);
  const [dataIni, setDataIni] = useState("");
  const [dataFim, setDataFim] = useState("");
  const [comb, setComb] = useState("todos");

  const todos = (db.abastecimentos || []).filter((a) => a.veiculoId === veiculo.id);
  const lista = todos
    .filter((a) => (!dataIni || (a.data || "") >= dataIni) && (!dataFim || (a.data || "") <= dataFim) && (comb === "todos" || a.combustivel === comb))
    .sort((a, b) => (b.data || "").localeCompare(a.data || "") || (Number(b.km) || 0) - (Number(a.km) || 0));
  const filtrando = !!(dataIni || dataFim || comb !== "todos");
  const totalLista = lista.reduce((s, a) => s + (Number(a.valorTotal) || 0), 0);
  const litrosLista = lista.reduce((s, a) => s + (Number(a.litros) || 0), 0);
  const precoMedio = litrosLista > 0 ? totalLista / litrosLista : null;
  const r = resumoConsumo(db, veiculo.id, dataIni, dataFim, comb);
  const semDados = r.qtd === 0;
  const limpar = () => { setDataIni(""); setDataFim(""); setComb("todos"); };

  const Card = ({ label, valor, sub, destaque }) => (
    <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: "14px 16px", boxShadow: t.shadow, minWidth: 0 }}>
      <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 5 }}>{label}</div>
      <div className="mono" style={{ fontSize: 20, fontWeight: 700, color: destaque || t.text }}>{valor}</div>
      {sub && <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 3 }}>{sub}</div>}
    </div>
  );

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
        <div style={{ fontSize: 13.5, fontWeight: 700, display: "flex", alignItems: "center", gap: 7 }}><Fuel size={15} color={t.primary} /> Resumo de consumo{filtrando ? " (filtrado)" : ""}</div>
        <button onClick={() => setModal({})} style={btnPrimary(t)}><Plus size={14} /> Novo abastecimento</button>
      </div>

      <div className="cards-row" style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0,1fr))", gap: 12, marginBottom: 12 }}>
        <Card label="Consumo (litro por km)" valor={semDados ? "—" : `${fmtDec(r.lPorKm, 3)} L/km`} sub={semDados ? null : `${fmtDec(r.kmPorL, 1)} km por litro`} />
        <Card label="Custo por km rodado" valor={semDados ? "—" : `${fmtBRL(r.rsPorKm)}/km`} sub={semDados ? null : `${fmtBRL(r.valor)} em ${fmtKm(r.dist)}`} />
        <Card label="Preço médio do litro" valor={precoMedio == null ? "—" : fmtBRL(precoMedio)} sub={litrosLista > 0 ? `${fmtLitros(litrosLista)} abastecidos` : null} />
        <Card label="Total gasto" valor={fmtBRL(totalLista)} sub={`${lista.length} abastecimento${lista.length === 1 ? "" : "s"}`} destaque={t.danger} />
      </div>

      {semDados && (
        <div style={{ fontSize: 12, color: t.textMuted, margin: "0 0 12px", lineHeight: 1.5 }}>
          Para calcular o consumo, registre pelo menos 2 abastecimentos com quilometragens diferentes (com litros informados).
        </div>
      )}

      {r.porCombustivel.length > 0 && (
        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 14px", marginBottom: 12, display: "flex", flexDirection: "column", gap: 7 }}>
          {r.porCombustivel.map((x) => (
            <div key={x.combustivel} style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", gap: 6, fontWeight: 700, minWidth: 92 }}>
                <span style={{ width: 9, height: 9, borderRadius: "50%", background: corCombustivel(t, x.combustivel) }} />{x.combustivel}
              </span>
              <span className="mono">{fmtDec(x.lPorKm, 3)} L/km</span>
              <span style={{ color: t.textMuted }}>({fmtDec(x.kmPorL, 1)} km/L)</span>
              <span className="mono">{fmtBRL(x.rsPorKm)}/km</span>
              <span style={{ color: t.textMuted }}>· {fmtKm(x.dist)} rodados</span>
            </div>
          ))}
        </div>
      )}

      <div className="os-filtros" style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", background: t.surface, border: `1px solid ${t.border}`, borderRadius: 12, padding: "10px 12px", marginBottom: 12 }}>
        <span style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, fontWeight: 600, color: t.textMuted }}><Calendar size={14} /> Período:</span>
        <InputData value={dataIni} onCommit={(v) => { if (v && v.slice(0, 7) !== (dataIni || "").slice(0, 7)) setDataFim(fimDoMesISO(v)); setDataIni(v); }} permitirVazio style={{ ...celInput(t), width: 150 }} />
        <span style={{ fontSize: 12, color: t.textMuted }}>até</span>
        <InputData value={dataFim} onCommit={setDataFim} permitirVazio style={{ ...celInput(t), width: 150 }} />
        <div style={{ display: "flex", gap: 6, marginLeft: "auto" }}>
          {[["todos", "Todos"], ...COMBUSTIVEIS.map((c) => [c, c])].map(([id, label]) => (
            <button key={id} onClick={() => setComb(id)} style={{ padding: "6px 11px", borderRadius: 8, border: `1px solid ${comb === id ? t.primary : t.border}`, background: comb === id ? `${t.primary}18` : "transparent", color: comb === id ? t.primary : t.text, fontWeight: 600, fontSize: 12 }}>{label}</button>
          ))}
        </div>
        {filtrando && <button onClick={limpar} style={{ display: "flex", alignItems: "center", gap: 4, background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 600 }}><X size={13} /> limpar</button>}
      </div>

      {todos.length === 0 ? (
        <EmptyState t={t} text="Nenhum abastecimento registrado para este veículo. Clique em “Novo abastecimento” para começar a acompanhar o consumo." />
      ) : lista.length === 0 ? (
        <EmptyState t={t} text="Nenhum abastecimento encontrado com esses filtros." />
      ) : (
        <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, boxShadow: t.shadow, overflowX: "auto" }} className="scrollbar">
          <table style={{ width: "100%", minWidth: 760, borderCollapse: "collapse", fontSize: 13 }}>
            <thead>
              <tr style={{ textAlign: "left", color: t.textMuted }}>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Data</th>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Descrição</th>
                <th style={{ ...thStyle, padding: "12px 16px" }}>Combustível</th>
                <th style={{ ...thStyle, padding: "12px 16px", textAlign: "right" }}>Km</th>
                <th style={{ ...thStyle, padding: "12px 16px", textAlign: "right" }}>Litros</th>
                <th style={{ ...thStyle, padding: "12px 16px", textAlign: "right" }}>R$/litro</th>
                <th style={{ ...thStyle, padding: "12px 16px", textAlign: "right" }}>Total</th>
                <th style={{ ...thStyle, padding: "12px 16px", width: 70 }}></th>
              </tr>
            </thead>
            <tbody>
              {lista.map((a) => {
                const cor = corCombustivel(t, a.combustivel);
                const precoL = Number(a.litros) > 0 ? (Number(a.valorTotal) || 0) / Number(a.litros) : null;
                return (
                  <tr key={a.id}>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px" }}>{dataBR(a.data)}</td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px", color: a.descricao ? t.text : t.textMuted, maxWidth: 240 }}>
                      <div style={{ whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{a.descricao || "—"}</div>
                      {a.grupoTransacoes
                        ? <div style={{ fontSize: 10.5, color: t.primary, display: "flex", alignItems: "center", gap: 4 }}><Receipt size={10} /> despesa lançada{Number(a.pagamento?.parcelas) > 1 ? ` · ${a.pagamento.parcelas}x` : ""}</div>
                        : <div style={{ fontSize: 10.5, color: t.textMuted, display: "flex", alignItems: "center", gap: 4 }}><Ban size={10} /> só registro</div>}
                    </td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px" }}>
                      <span style={{ fontSize: 11, fontWeight: 700, color: cor, background: `${cor}1A`, padding: "3px 8px", borderRadius: 6 }}>{a.combustivel}</span>
                    </td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", textAlign: "right" }}>{fmtKm(a.km)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", textAlign: "right" }}>{fmtDec(a.litros, 2)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", textAlign: "right", color: t.textMuted }}>{precoL == null ? "—" : fmtBRL(precoL)}</td>
                    <td className="mono" style={{ ...tdStyle(t), padding: "10px 16px", textAlign: "right", fontWeight: 700, color: t.danger }}>{fmtBRL(a.valorTotal)}</td>
                    <td style={{ ...tdStyle(t), padding: "10px 16px" }}>
                      <div style={{ display: "flex", gap: 6, justifyContent: "flex-end" }}>
                        <IconBtn t={t} title="Editar" onClick={() => setModal({ dado: a })}><Pencil size={13} /></IconBtn>
                        <IconBtn t={t} title="Excluir" onClick={() => setExcluindo(a)} danger><Trash2 size={13} /></IconBtn>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {modal && (
        <ModalAbastecimento
          t={t} db={db} dado={modal.dado} veiculoIdInicial={veiculo.id}
          onClose={() => setModal(null)}
          onSave={(d) => { onSalvar(d); setModal(null); }}
        />
      )}
      {excluindo && (
        <ModalConfirmarExclusao
          t={t} titulo="Excluir abastecimento"
          mensagem={`Excluir o abastecimento de ${dataBR(excluindo.data)} (${fmtBRL(excluindo.valorTotal)}, ${fmtKm(excluindo.km)})? Isso muda o cálculo de consumo.${(db.transacoes || []).filter((tx) => tx.abastecimentoId === excluindo.id).length ? ` As ${(db.transacoes || []).filter((tx) => tx.abastecimentoId === excluindo.id).length} despesa(s) geradas em Transações também serão removidas (inclusive as já pagas).` : ""}`}
          textoConfirmar="Excluir" iconeConfirmar={Trash2}
          onClose={() => setExcluindo(null)}
          onConfirmar={() => { onExcluir(excluindo); setExcluindo(null); }}
        />
      )}
    </div>
  );
}

/* Preço do litro com máscara de 3 casas (estilo bomba: 5,899) */
function PrecoLitroInput({ milesimos, onChange, t }) {
  const display = ((Number(milesimos) || 0) / 1000).toLocaleString("pt-BR", { minimumFractionDigits: 3, maximumFractionDigits: 3 });
  const handle = (e) => {
    const digits = e.target.value.replace(/\D/g, "").replace(/^0+(?=\d)/, "");
    onChange(digits === "" ? 0 : parseInt(digits, 10));
  };
  return <input inputMode="numeric" value={display} onChange={handle} style={inputStyle(t)} placeholder="0,000" />;
}

function ModalAbastecimento({ t, db, dado, veiculoIdInicial, onClose, onSave }) {
  const [veiculoId, setVeiculoId] = useState(dado?.veiculoId || veiculoIdInicial || "");
  const [descricao, setDescricao] = useState(dado?.descricao || "");
  const [combustivel, setCombustivel] = useState(dado?.combustivel || COMBUSTIVEIS[0]);
  const [data, setData] = useState(dado?.data || hojeISO());
  const [km, setKm] = useState(dado?.km ? String(dado.km) : "");
  const [centavos, setCentavos] = useState(dado?.valorTotal ? Math.round(Number(dado.valorTotal) * 100) : 0);
  // Preço do litro em milésimos de real (bombas mostram 3 casas, ex: 5,899)
  const [precoMil, setPrecoMil] = useState(
    dado?.precoLitro ? Math.round(Number(dado.precoLitro) * 1000)
      : (dado?.valorTotal && dado?.litros ? Math.round((Number(dado.valorTotal) / Number(dado.litros)) * 1000) : 0)
  );

  const veiculos = ordenarPorNome((db.veiculos || []).filter((v) => v.status !== "inativo" || v.id === veiculoId));
  const veiculo = (db.veiculos || []).find((v) => v.id === veiculoId);
  // km mais alto já registrado, ignorando o próprio registro quando estiver editando
  const kmAnterior = veiculo ? kmAtualVeiculo({ ...db, abastecimentos: (db.abastecimentos || []).filter((a) => a.id !== dado?.id) }, veiculo) : 0;
  const nKm = Number(km) || 0;
  const valor = centavos / 100; // valor pago (digitado)
  const nLitros = precoMil > 0 ? Math.round((valor / (precoMil / 1000)) * 100) / 100 : 0; // litros = valor ÷ preço do litro
  const kmMenor = nKm > 0 && kmAnterior > 0 && nKm < kmAnterior;

  /* ---------- Pagamento / despesa em Transações ---------- */
  const jaTemDespesa = !!dado?.grupoTransacoes;
  const txGeradas = jaTemDespesa ? (db.transacoes || []).filter((tx) => tx.abastecimentoId === dado.id) : [];
  const ultimoPg = [...(db.abastecimentos || [])].filter((a) => a.veiculoId === (dado?.veiculoId || veiculoIdInicial) && a.pagamento?.origemId).sort((a, b) => (b.data || "").localeCompare(a.data || ""))[0]?.pagamento;
  const pg0 = dado?.pagamento || {};
  const contasAtivas = (db.contas || []).filter((c) => c.status === "ativo");
  const cartoesAtivos = (db.cartoes || []).filter((c) => c.status === "ativo");
  const classif0 = classificacaoAbastecimento(db, (db.veiculos || []).find((v) => v.id === (dado?.veiculoId || veiculoIdInicial || "")));
  const [gerarDespesa, setGerarDespesa] = useState(dado ? false : true);
  const [origem, setOrigem] = useState(pg0.origemId ? `${pg0.origemTipo}:${pg0.origemId}` : (ultimoPg?.origemId && [...contasAtivas.map((c) => `conta:${c.id}`), ...cartoesAtivos.map((c) => `cartao:${c.id}`)].includes(`${ultimoPg.origemTipo}:${ultimoPg.origemId}`) ? `${ultimoPg.origemTipo}:${ultimoPg.origemId}` : ""));
  const [parcelas, setParcelas] = useState(pg0.parcelas || 1);
  const [vencimento, setVencimento] = useState(pg0.vencimento || (dado?.data || hojeISO()));
  const [categoriaId, setCategoriaId] = useState(pg0.categoriaId || classif0.categoriaId);
  const [subcategoriaId, setSubcategoriaId] = useState(pg0.subcategoriaId || classif0.subcategoriaId);
  const [jaPaga, setJaPaga] = useState(false);
  const [origemTipo, origemId] = origem ? origem.split(":") : ["", ""];
  const nParcelas = Math.max(1, Number(parcelas) || 1);
  const categoriasDesp = ordenarPorNome((db.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo"));
  const subcategoriasDesp = ordenarPorNome((db.subcategorias || []).filter((sc) => sc.categoriaId === categoriaId && sc.status === "ativo"));
  const escolherOrigem = (valorSel) => {
    setOrigem(valorSel);
    const [tp, id] = valorSel.split(":");
    if (tp === "cartao") {
      const cartao = cartoesAtivos.find((c) => c.id === id);
      const venc = cartao ? proximaDataDoMes(cartao.diaVencimento) : null;
      if (venc) setVencimento(venc);
      setJaPaga(false);
    } else if (tp === "conta") {
      setVencimento(data);
    }
  };
  const trocarVeiculo = (id) => {
    setVeiculoId(id);
    if (!dado) {
      const c = classificacaoAbastecimento(db, (db.veiculos || []).find((v) => v.id === id));
      setCategoriaId(c.categoriaId); setSubcategoriaId(c.subcategoriaId);
    }
  };
  useEffect(() => { if (origemTipo === "conta" && !pg0.vencimento) setVencimento(data); }, [data]); // eslint-disable-line react-hooks/exhaustive-deps
  const lancando = !jaTemDespesa && gerarDespesa;
  const valido = !!veiculoId && !!data && nKm > 0 && nLitros > 0 && valor > 0 && (!lancando || (!!origemTipo && !!vencimento));

  return (
    <ModalShell t={t} title={dado ? "Editar abastecimento" : "Novo abastecimento"} onClose={onClose} maxWidth={460}>
      <Field label="Veículo" t={t} icon={<Car size={14} />}>
        <select value={veiculoId} onChange={(e) => trocarVeiculo(e.target.value)} style={selectStyle(t)}>
          <option value="">Selecione…</option>
          {veiculos.map((v) => <option key={v.id} value={v.id}>{v.nome}{v.ano ? ` (${v.ano})` : ""}</option>)}
        </select>
      </Field>
      <Field label="Descrição" t={t} icon={<StickyNote size={14} />}>
        <input value={descricao} onChange={(e) => setDescricao(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: POSTO SHELL, VIAGEM A RIBEIRÃO…" />
      </Field>

      <div style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted, marginBottom: 6 }}>Combustível</div>
      <div style={{ display: "flex", gap: 8, marginBottom: 13 }}>
        {COMBUSTIVEIS.map((c) => {
          const ativo = combustivel === c;
          const cor = corCombustivel(t, c);
          return (
            <button key={c} type="button" onClick={() => setCombustivel(c)} style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 7, padding: "10px 12px", borderRadius: 10, border: `1.5px solid ${ativo ? cor : t.border}`, background: ativo ? `${cor}18` : "transparent", color: ativo ? cor : t.text, fontWeight: 700, fontSize: 13.5 }}>
              <Fuel size={14} /> {c}
            </button>
          );
        })}
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 8 }}>
        <Field label="Data" t={t} icon={<Calendar size={14} />}>
          <input type="date" value={data} onChange={(e) => setData(e.target.value)} style={inputStyle(t)} />
        </Field>
        <Field label="Quilometragem" t={t} icon={<Gauge size={14} />}>
          <input inputMode="numeric" value={km} onChange={(e) => setKm(e.target.value.replace(/\D/g, ""))} style={inputStyle(t)} placeholder={kmAnterior ? String(kmAnterior) : "0"} />
        </Field>
        <Field label="Valor" t={t} icon={<DollarSign size={14} />}>
          <CurrencyInput centavos={centavos} onChange={setCentavos} t={t} placeholder="0,00" />
        </Field>
        <Field label="Preço do litro" t={t} icon={<DollarSign size={14} />}>
          <PrecoLitroInput milesimos={precoMil} onChange={setPrecoMil} t={t} />
        </Field>
      </div>

      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 10, padding: "11px 14px", margin: "4px 0 14px" }}>
        <span style={{ fontSize: 12.5, fontWeight: 600, color: t.textMuted }}><Fuel size={13} style={{ display: "inline", marginRight: 5 }} />Litros (calculado)</span>
        <strong className="mono" style={{ fontSize: 18, color: nLitros > 0 ? t.text : t.textMuted }}>{nLitros > 0 ? fmtLitros(nLitros) : "—"}</strong>
      </div>
      {kmMenor && (
        <p style={{ fontSize: 11.5, color: t.accent, margin: "-4px 0 12px", lineHeight: 1.5 }}>
          Esse km é menor que o último registrado ({fmtKm(kmAnterior)}) — confira o número, pois ele afeta o cálculo de consumo.
        </p>
      )}

      {/* ---------- PAGAMENTO ---------- */}
      <div style={{ background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 12, padding: "12px 12px 2px", marginBottom: 14 }}>
        <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, marginBottom: 10, display: "flex", alignItems: "center", gap: 6 }}><Wallet size={14} /> Pagamento</div>
        {jaTemDespesa ? (
          <div style={{ fontSize: 12, color: t.text, lineHeight: 1.55, marginBottom: 12 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 6, fontWeight: 700, marginBottom: 4 }}><Receipt size={13} color={t.primary} /> Despesa já lançada em Transações</div>
            {txGeradas.length > 0
              ? <>{txGeradas.length} lançamento(s), total <strong className="mono">{fmtBRL(txGeradas.reduce((sm, x) => sm + (Number(x.valor) || 0), 0))}</strong>.</>
              : <>Os lançamentos foram removidos de Transações.</>}
            <div style={{ color: t.textMuted, marginTop: 4 }}>Alterar valor ou litros aqui não muda as despesas já lançadas — ajuste-as em Transações, se precisar.</div>
          </div>
        ) : (<>
          <label style={{ display: "flex", alignItems: "flex-start", gap: 9, padding: "10px 12px", marginBottom: 12, borderRadius: 10, cursor: "pointer", border: `1px solid ${gerarDespesa ? t.primary : t.border}`, background: gerarDespesa ? `${t.primary}12` : t.surface }}>
            <input type="checkbox" checked={gerarDespesa} onChange={(e) => setGerarDespesa(e.target.checked)} style={{ marginTop: 2 }} />
            <span>
              <span style={{ display: "block", fontSize: 13, fontWeight: 700, color: t.text }}>Gerar despesa em Transações</span>
              <span style={{ display: "block", fontSize: 11.5, color: t.textMuted, marginTop: 2 }}>Desmarque para só registrar o abastecimento (ex.: pago com vale-alimentação) e acompanhar o consumo, sem criar conta a pagar.</span>
            </span>
          </label>
          {gerarDespesa && (<>
            <Field label="Pagar com" t={t} icon={origemTipo === "cartao" ? <CreditCard size={14} /> : <Wallet size={14} />}>
              <select value={origem} onChange={(e) => escolherOrigem(e.target.value)} style={selectStyle(t)}>
                <option value="">Selecione conta ou cartão</option>
                {contasAtivas.length > 0 && <optgroup label="Contas">{contasAtivas.map((c) => <option key={c.id} value={`conta:${c.id}`}>{c.nomeConta}</option>)}</optgroup>}
                {cartoesAtivos.length > 0 && <optgroup label="Cartões de crédito">{cartoesAtivos.map((c) => <option key={c.id} value={`cartao:${c.id}`}>{c.nome}</option>)}</optgroup>}
              </select>
            </Field>
            <div style={{ display: "grid", gridTemplateColumns: "minmax(0,0.8fr) minmax(0,1.2fr)", gap: 8 }}>
              <Field label="Parcelas" t={t} icon={<Repeat size={14} />}>
                <input type="number" min="1" max="36" value={parcelas} onChange={(e) => setParcelas(e.target.value)} style={inputStyle(t)} />
              </Field>
              <Field label={nParcelas > 1 ? "1º vencimento" : "Vencimento"} t={t} icon={<CalendarClock size={14} />}>
                <input type="date" value={vencimento} onChange={(e) => setVencimento(e.target.value)} style={inputStyle(t)} />
              </Field>
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 8 }}>
              <Field label="Categoria" t={t} icon={<Tags size={14} />}>
                <select value={categoriaId || ""} onChange={(e) => { setCategoriaId(e.target.value); setSubcategoriaId(""); }} style={selectStyle(t)}>
                  <option value="">Sem categoria</option>
                  {categoriasDesp.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
                </select>
              </Field>
              <Field label="Subcategoria" t={t} icon={<Tags size={14} />}>
                <select value={subcategoriaId} onChange={(e) => setSubcategoriaId(e.target.value)} disabled={!categoriaId} style={{ ...selectStyle(t), opacity: categoriaId ? 1 : 0.5 }}>
                  <option value="">{categoriaId ? "Sem subcategoria" : "Selecione a categoria"}</option>
                  {subcategoriasDesp.map((sc) => <option key={sc.id} value={sc.id}>{sc.nome}</option>)}
                </select>
              </Field>
            </div>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
              <span style={{ fontSize: 12.5, color: t.text }}>
                {valor > 0 ? (nParcelas > 1 ? <>Vai gerar <strong>{nParcelas} despesas</strong> de <strong className="mono">{fmtBRL(valor / nParcelas)}</strong></> : <>Vai gerar <strong>1 despesa</strong> de <strong className="mono">{fmtBRL(valor)}</strong></>) : <span style={{ color: t.textMuted }}>Informe preço e litros para calcular.</span>}
              </span>
              {origemTipo === "conta" && (
                <label style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12.5, fontWeight: 600, cursor: "pointer" }}>
                  <input type="checkbox" checked={jaPaga} onChange={(e) => setJaPaga(e.target.checked)} /> {nParcelas > 1 ? "1ª parcela já paga" : "Já foi paga"}
                </label>
              )}
            </div>
          </>)}
          {!gerarDespesa && (
            <div style={{ fontSize: 12.5, color: t.text, display: "flex", alignItems: "center", gap: 6, marginBottom: 12 }}>
              <Ban size={13} color={t.textMuted} /> <span><strong>Nenhuma despesa</strong> será criada em Transações. O abastecimento entra só no histórico e no consumo do veículo.</span>
            </div>
          )}
        </>)}
      </div>

      <button
        disabled={!valido}
        onClick={() => {
          const payload = { id: dado?.id, veiculoId, descricao: descricao.trim(), combustivel, data, km: nKm, litros: nLitros, precoLitro: precoMil / 1000, valorTotal: valor };
          if (!jaTemDespesa) {
            payload.gerarDespesa = gerarDespesa;
            payload.pagamento = gerarDespesa ? { origemTipo, origemId, parcelas: nParcelas, vencimento, categoriaId: categoriaId || null, subcategoriaId: categoriaId ? (subcategoriaId || null) : null, jaPaga: origemTipo === "conta" && jaPaga } : null;
          }
          onSave(payload);
        }}
        style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}
      >
        {lancando ? <><Receipt size={15} /> Salvar e lançar despesa {valor > 0 ? fmtBRL(valor) : ""}</> : <><Check size={15} /> {jaTemDespesa ? "Salvar abastecimento" : "Salvar sem gerar despesa"}</>}
      </button>
    </ModalShell>
  );
}

function ModalVeiculo({ t, db, dado, onClose, onSave }) {
  const [nome, setNome] = useState(dado?.nome || "");
  const [ano, setAno] = useState(dado?.ano || "");
  const [cor, setCor] = useState(dado?.cor || "");
  const [imagem, setImagem] = useState(dado?.imagem || null);
  const [erroImg, setErroImg] = useState("");
  const escolherFoto = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErroImg("");
    if (!file.type.startsWith("image/")) { setErroImg("Selecione um arquivo de imagem."); return; }
    try { setImagem(await fileToFitDataURL(file, 800, 450)); } catch (err) { setErroImg("Não foi possível carregar essa imagem."); }
  };
  // "" = automático (Variável + subcategoria "Manutenção <nome do veículo>")
  const [categoriaPadraoId, setCategoriaPadraoId] = useState(dado?.categoriaPadraoId || "");
  const [subcategoriaPadraoId, setSubcategoriaPadraoId] = useState(dado?.subcategoriaPadraoId || "");
  const categorias = ordenarPorNome((db.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo"));
  const subcategorias = ordenarPorNome((db.subcategorias || []).filter((sc) => sc.categoriaId === categoriaPadraoId && sc.status === "ativo"));
  const sugestao = sugerirClassificacaoVeiculo(db, { nome });
  const nomeCat = (id) => (db.categorias || []).find((c) => c.id === id)?.nome;
  const nomeSub = (id) => (db.subcategorias || []).find((sc) => sc.id === id)?.nome;
  const valido = nome.trim() && String(ano).trim();
  return (
    <ModalShell t={t} title={dado ? "Editar Veículo" : "Novo Veículo"} onClose={onClose}>
      <label style={{ display: "block", cursor: "pointer", marginBottom: 6 }}>
        <div style={{ aspectRatio: "16 / 9", maxWidth: 360, borderRadius: 12, overflow: "hidden", background: t.surfaceAlt, border: `1.5px dashed ${t.border}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
          {imagem ? <img src={imagem} alt="" style={{ width: "100%", height: "100%", objectFit: "cover" }} /> : (
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 6, color: t.textMuted }}>
              <ImagePlus size={20} />
              <span style={{ fontSize: 11 }}>Adicionar foto do veículo</span>
            </div>
          )}
        </div>
        <input type="file" accept="image/*" onChange={escolherFoto} style={{ display: "none" }} />
      </label>
      <div style={{ fontSize: 11, color: t.textMuted, marginBottom: 6 }}>Tamanho ideal: <strong>800 × 450 px</strong> (16:9, paisagem). Fotos de outro formato não são cortadas: ficam inteiras sobre um fundo desfocado.</div>
      {erroImg && <div style={{ color: t.danger, fontSize: 12, marginBottom: 8 }}>{erroImg}</div>}
      {imagem && <button type="button" onClick={() => setImagem(null)} style={{ background: "none", border: "none", color: t.textMuted, fontSize: 11.5, marginBottom: 10 }}>Remover foto</button>}
      <Field label="Nome do veículo" t={t} icon={<Car size={14} />}>
        <input value={nome} onChange={(e) => setNome(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: HONDA CIVIC, MOTO CG 160…" autoFocus />
      </Field>
      <Field label="Ano" t={t} icon={<Calendar size={14} />}>
        <input inputMode="numeric" value={ano} onChange={(e) => setAno(e.target.value.replace(/[^\d/]/g, "").slice(0, 9))} style={inputStyle(t)} placeholder="EX: 2019 ou 2019/2020" />
      </Field>
      <Field label="Cor" t={t} icon={<span style={{ width: 12, height: 12, borderRadius: "50%", background: corVeiculoHex(cor) || "transparent", border: `1px solid ${t.border}`, display: "inline-block" }} />}>
        <input value={cor} onChange={(e) => setCor(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: PRATA" />
      </Field>
      <div style={{ display: "flex", flexWrap: "wrap", gap: 6, margin: "-4px 0 16px" }}>
        {Object.entries(CORES_VEICULO).slice(0, 8).map(([nomeCor, hex]) => (
          <button key={nomeCor} type="button" onClick={() => setCor(nomeCor)} title={nomeCor} style={{ display: "flex", alignItems: "center", gap: 5, padding: "4px 8px", borderRadius: 7, border: `1px solid ${normalizarNomeCategoria(cor) === nomeCor ? t.primary : t.border}`, background: "transparent", color: t.text, fontSize: 10.5 }}>
            <span style={{ width: 10, height: 10, borderRadius: "50%", background: hex, border: `1px solid ${t.border}` }} />{nomeCor.charAt(0) + nomeCor.slice(1).toLowerCase()}
          </button>
        ))}
      </div>
      <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, margin: "4px 0 8px" }}>Classificação das despesas deste veículo</div>
      <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 8 }}>
        <Field label="Categoria" t={t} icon={<Tags size={14} />}>
          <select value={categoriaPadraoId} onChange={(e) => { setCategoriaPadraoId(e.target.value); setSubcategoriaPadraoId(""); }} style={selectStyle(t)}>
            <option value="">Automático</option>
            {categorias.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
          </select>
        </Field>
        <Field label="Subcategoria" t={t} icon={<Tags size={14} />}>
          <select value={subcategoriaPadraoId} onChange={(e) => setSubcategoriaPadraoId(e.target.value)} disabled={!categoriaPadraoId} style={{ ...selectStyle(t), opacity: categoriaPadraoId ? 1 : 0.5 }}>
            <option value="">{categoriaPadraoId ? "Sem subcategoria" : "Automático"}</option>
            {subcategorias.map((sc) => <option key={sc.id} value={sc.id}>{sc.nome}</option>)}
          </select>
        </Field>
      </div>
      {!categoriaPadraoId && (
        <p style={{ fontSize: 11, color: t.textMuted, margin: "-6px 0 14px", lineHeight: 1.5 }}>
          {nomeCat(sugestao.categoriaId)
            ? <>Automático: <strong>{nomeCat(sugestao.categoriaId)}</strong>{sugestao.subcategoriaId ? <> › <strong>{nomeSub(sugestao.subcategoriaId)}</strong></> : <> — nenhuma subcategoria “Manutenção {palavrasNomeVeiculo(nome).slice(-1)[0] || "…"}” encontrada em {nomeCat(sugestao.categoriaId)}</>}</>
            : "Automático: crie a categoria “Variável” com a subcategoria “Manutenção <veículo>”, ou escolha acima."}
        </p>
      )}
      <button disabled={!valido} onClick={() => onSave({ id: dado?.id, nome: nome.trim(), ano: String(ano).trim(), cor: cor.trim(), imagem, categoriaPadraoId: categoriaPadraoId || null, subcategoriaPadraoId: categoriaPadraoId ? (subcategoriaPadraoId || null) : null })} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center", opacity: valido ? 1 : 0.6 }}>
        <Check size={15} /> Salvar
      </button>
    </ModalShell>
  );
}

/* PDF da OS — gerado no próprio navegador (jsPDF, carregado só quando usado) e baixado como arquivo */
async function gerarPdfOS({ os, veiculo, origemNome, origemTipo, categoriaNome, subcategoriaNome, transacoes }) {
  const [{ jsPDF }, { default: autoTable }] = await Promise.all([import("jspdf"), import("jspdf-autotable")]);
  const doc = new jsPDF({ unit: "mm", format: "a4" });
  const W = doc.internal.pageSize.getWidth();
  const M = 14;
  const azul = [42, 120, 214], cinza = [92, 91, 86], laranja = [235, 104, 52];
  const total = totalOS(os);
  const pg = os.pagamento || {};
  const parcelas = Math.max(1, Number(pg.parcelas) || 1);
  const statusLabel = (STATUS_OS[os.status] || STATUS_OS.aberta).label;

  // Cabeçalho
  doc.setFillColor(...azul); doc.rect(0, 0, W, 24, "F");
  doc.setTextColor(255); doc.setFont("helvetica", "bold"); doc.setFontSize(16);
  doc.text(`ORDEM DE SERVIÇO  ${fmtNumeroOS(os.numero)}`, M, 15);
  doc.setFontSize(10); doc.setFont("helvetica", "normal");
  doc.text(`${os.tipo === "Documento" ? "Documento" : os.tipo === "Acessório" ? "Acessório" : "Manutenção"} · ${statusLabel}`, W - M, 15, { align: "right" });

  // Dados gerais (2 colunas)
  doc.setTextColor(0);
  let y = 34;
  const campo = (rotulo, valor, x) => {
    doc.setFontSize(8); doc.setTextColor(...cinza); doc.text(rotulo.toUpperCase(), x, y);
    doc.setFontSize(10.5); doc.setTextColor(0); doc.text(String(valor || "—"), x, y + 5);
  };
  const col2 = W / 2 + 4;
  campo("Veículo", veiculo ? `${veiculo.nome}${veiculo.ano ? ` · ${veiculo.ano}` : ""}${veiculo.cor ? ` · ${veiculo.cor}` : ""}` : "—", M);
  campo("Data da OS", dataBR(os.data), col2);
  y += 13;
  campo(os.tipo === "Documento" ? "Órgão / fornecedor" : "Oficina / fornecedor", os.oficina, M);
  campo("Km", os.km ? Number(os.km).toLocaleString("pt-BR") : "—", col2);
  y += 12;

  // Itens
  autoTable(doc, {
    startY: y,
    margin: { left: M, right: M },
    head: [["Item", "Descrição", "Qtd", "Preço unit.", "Total"]],
    body: (os.itens || []).map((i) => [i.item, i.descricao || "", String(i.qtd).replace(".", ","), fmtBRL(i.precoUnit), fmtBRL(totalItemOS(i))]),
    foot: [[{ content: "TOTAL DA OS", colSpan: 4, styles: { halign: "right" } }, { content: fmtBRL(total), styles: { halign: "right" } }]],
    theme: "grid",
    styles: { fontSize: 9.5, cellPadding: 2.4, lineColor: [225, 224, 217], lineWidth: 0.2, textColor: 20 },
    headStyles: { fillColor: [238, 240, 237], textColor: cinza, fontStyle: "bold", fontSize: 8.5 },
    footStyles: { fillColor: [252, 252, 251], textColor: laranja, fontStyle: "bold", fontSize: 11 },
    columnStyles: { 0: { cellWidth: 42 }, 2: { cellWidth: 14, halign: "center" }, 3: { cellWidth: 28, halign: "right" }, 4: { cellWidth: 30, halign: "right", fontStyle: "bold" } }
  });
  y = doc.lastAutoTable.finalY + 10;

  // Pagamento
  const garantirEspaco = (h) => { if (y + h > doc.internal.pageSize.getHeight() - 16) { doc.addPage(); y = 20; } };
  garantirEspaco(40);
  doc.setFont("helvetica", "bold"); doc.setFontSize(11); doc.setTextColor(0); doc.text("Pagamento", M, y); y += 6;
  doc.setFont("helvetica", "normal");
  if (os.semFinanceiro) {
    campo("Pago com", origemNome ? `${origemNome} (${origemTipo === "cartao" ? "cartão de crédito" : "conta"})` : "Não informado", M);
    campo("Lançamento financeiro", "Não gera contas a pagar (só registro)", col2);
    y += 16;
  } else {
  campo("Pago com", origemNome ? `${origemNome} (${origemTipo === "cartao" ? "cartão de crédito" : "conta"})` : "Não definido", M);
  campo("Condição", parcelas > 1 ? `${parcelas}x de ${fmtBRL(total / parcelas)}` : "À vista", col2);
  y += 13;
  campo(parcelas > 1 ? "1º vencimento" : "Vencimento", dataBR(pg.vencimento), M);
  campo("Categoria", categoriaNome ? `${categoriaNome}${subcategoriaNome ? ` › ${subcategoriaNome}` : ""}` : "—", col2);
  y += 16;
  }

  if (transacoes && transacoes.length) {
    autoTable(doc, {
      startY: y,
      margin: { left: M, right: M },
      head: [["Parcela", "Vencimento", "Valor", "Situação"]],
      body: [...transacoes].sort((a, b) => (a.parcelaAtual || 1) - (b.parcelaAtual || 1)).map((tx) => [
        tx.parcelaTotal > 1 ? `${tx.parcelaAtual}/${tx.parcelaTotal}` : "Única", dataBR(tx.data), fmtBRL(tx.valor),
        tx.status === "concluido" ? "Paga" : tx.status === "cancelado" ? "Cancelada" : "Pendente"
      ]),
      theme: "grid",
      styles: { fontSize: 9, cellPadding: 2, lineColor: [225, 224, 217], lineWidth: 0.2, textColor: 20 },
      headStyles: { fillColor: [238, 240, 237], textColor: cinza, fontStyle: "bold", fontSize: 8.5 },
      columnStyles: { 2: { halign: "right" } }
    });
    y = doc.lastAutoTable.finalY + 8;
  }

  if (os.observacao) {
    garantirEspaco(18);
    doc.setFont("helvetica", "bold"); doc.setFontSize(11); doc.text("Observações", M, y); y += 5.5;
    doc.setFont("helvetica", "normal"); doc.setFontSize(10);
    const linhas = doc.splitTextToSize(os.observacao, W - 2 * M);
    doc.text(linhas, M, y); y += linhas.length * 4.6 + 4;
  }
  if (os.anexos && os.anexos.length) {
    garantirEspaco(10 + os.anexos.length * 5);
    doc.setFont("helvetica", "bold"); doc.setFontSize(11); doc.text(`Anexos (${os.anexos.length})`, M, y); y += 5.5;
    doc.setFont("helvetica", "normal"); doc.setFontSize(9.5); doc.setTextColor(...cinza);
    os.anexos.forEach((a) => { doc.text(`• ${a.nome}`, M, y); y += 4.8; });
  }

  // Rodapé em todas as páginas
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i);
    doc.setFontSize(8); doc.setTextColor(150);
    doc.text(`Orçamento Familiar · gerado em ${new Date().toLocaleString("pt-BR")}`, M, doc.internal.pageSize.getHeight() - 8);
    doc.text(`${i}/${n}`, W - M, doc.internal.pageSize.getHeight() - 8, { align: "right" });
  }

  const nomeVeic = nomeArquivoSeguro(veiculo?.nome || "veiculo").replace(/_+/g, "-").toLowerCase();
  doc.save(`${fmtNumeroOS(os.numero).replace(" ", "-")}_${nomeVeic}_${os.data || ""}.pdf`);
}

const novoItemOS = () => ({ id: uid(), item: "", descricao: "", qtd: 1, precoUnit: 0 });

/* Checkboxes "Manutenções realizadas nesta OS" — zeram a contagem dos lembretes marcados a partir do km da OS */
function LembretesRealizadosOS({ t, veiculo, selecionados, km, onChange }) {
  const lembretes = (veiculo?.lembretes || []).filter((l) => l.ativo !== false || selecionados.includes(l.id));
  if (!lembretes.length) return null;
  const alternar = (id) => onChange(selecionados.includes(id) ? selecionados.filter((x) => x !== id) : [...selecionados, id]);
  return (
    <div style={{ border: `1px solid ${t.border}`, borderRadius: 12, padding: 12, marginTop: 12 }}>
      <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, marginBottom: 8, display: "flex", alignItems: "center", gap: 6 }}><Bell size={14} /> Manutenções realizadas nesta OS</div>
      <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
        {lembretes.map((l) => {
          const on = selecionados.includes(l.id);
          return (
            <label key={l.id} style={{ display: "flex", alignItems: "center", gap: 7, padding: "6px 10px", borderRadius: 8, border: `1px solid ${on ? t.primary : t.border}`, background: on ? `${t.primary}14` : "transparent", fontSize: 12.5, fontWeight: 600, cursor: "pointer" }}>
              <input type="checkbox" checked={on} onChange={() => alternar(l.id)} /> {l.nome}
            </label>
          );
        })}
      </div>
      {selecionados.length > 0 && !(Number(km) > 0) && <div style={{ fontSize: 11.5, color: t.accent, marginTop: 8 }}>Preencha o <strong>Km atual</strong> da OS — é dele que a contagem recomeça.</div>}
      {selecionados.length > 0 && Number(km) > 0 && <div style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>A contagem desses lembretes recomeça em {fmtKm(km)}.</div>}
    </div>
  );
}

function ModalOrdemServico({ t, db, dado, veiculoIdInicial, tipoInicial, proximoNumero, onClose, onSalvar, onCancelarOS, onExcluirOS, onAtualizarAnexos, onAtualizarLembretes, onAtualizarOficina, onMoverTipoOS }) {
  const somenteLeitura = dado && dado.status !== "aberta";
  const tipoTrocavelAposLancar = !!dado && dado.status !== "cancelada" && dado.tipo !== "Documento";
  const [osId] = useState(() => dado?.id || uid()); // id já reservado pra OS nova, usado na pasta dos anexos
  const [anexos, setAnexos] = useState(dado?.anexos || []);
  const anexosNovosNaoSalvos = useRef([]); // OS nova: arquivos enviados que precisam ser apagados se ela for descartada
  const pg0 = dado?.pagamento || {};
  const [veiculoId, setVeiculoId] = useState(dado?.veiculoId || veiculoIdInicial || "");
  const [tipo, setTipo] = useState(dado?.tipo || tipoInicial || "Manutenção");
  const [data, setData] = useState(dado?.data || hojeISO());
  const [km, setKm] = useState(dado?.km || "");
  const [lembretesRealizados, setLembretesRealizados] = useState(dado?.lembretesRealizados || []);
  const mudarLembretes = (lista) => {
    setLembretesRealizados(lista);
    if (dado && dado.status !== "aberta") onAtualizarLembretes(dado.id, lista); // OS lançada: grava na hora
  };
  const [oficina, setOficina] = useState(dado?.oficina || "");
  const [observacao, setObservacao] = useState(dado?.observacao || "");
  const [itens, setItens] = useState(dado?.itens?.length ? dado.itens : [novoItemOS()]);
  const [origem, setOrigem] = useState(pg0.origemId ? `${pg0.origemTipo}:${pg0.origemId}` : "");
  const [parcelas, setParcelas] = useState(pg0.parcelas || 1);
  const [vencimento, setVencimento] = useState(pg0.vencimento || hojeISO());
  const classifInicial = dado ? null : classificacaoVeiculo(db, (db.veiculos || []).find((v) => v.id === (veiculoIdInicial || "")));
  const [categoriaId, setCategoriaId] = useState(dado ? (pg0.categoriaId || "") : classifInicial.categoriaId);
  const [subcategoriaId, setSubcategoriaId] = useState(dado ? (pg0.subcategoriaId || "") : classifInicial.subcategoriaId);
  // OS nova: ao trocar o veículo, reaplica a classificação padrão dele (Variável › Manutenção <veículo>)
  const trocarVeiculo = (id) => {
    setVeiculoId(id);
    if (!dado) {
      const c = classificacaoVeiculo(db, (db.veiculos || []).find((v) => v.id === id));
      setCategoriaId(c.categoriaId); setSubcategoriaId(c.subcategoriaId);
    }
  };
  const mudarAnexos = (lista, mudanca) => {
    setAnexos(lista);
    if (dado) { onAtualizarAnexos(dado.id, lista, mudanca); return; }
    if (mudanca?.adicionados) anexosNovosNaoSalvos.current.push(...mudanca.adicionados);
    if (mudanca?.removidos) anexosNovosNaoSalvos.current = anexosNovosNaoSalvos.current.filter((a) => !mudanca.removidos.some((r) => r.id === a.id));
  };
  const fechar = () => {
    if (!dado && anexosNovosNaoSalvos.current.length) anexosStorage.remover(anexosNovosNaoSalvos.current).catch(() => {});
    onClose();
  };
  const [jaPaga, setJaPaga] = useState(!!pg0.jaPaga);
  const [semFinanceiro, setSemFinanceiro] = useState(!!dado?.semFinanceiro); // OS só para registro, não gera contas a pagar
  const [confirmarCancelar, setConfirmarCancelar] = useState(false);
  const [confirmarExcluir, setConfirmarExcluir] = useState(false);
  const [textoExcluir, setTextoExcluir] = useState("");

  const veiculosAtivos = (db.veiculos || []).filter((v) => v.status === "ativo" || v.id === veiculoId);
  const contasAtivas = db.contas.filter((c) => c.status === "ativo");
  const cartoesAtivos = (db.cartoes || []).filter((c) => c.status === "ativo");
  const categorias = ordenarPorNome(db.categorias.filter((c) => c.tipo === "Despesa" && c.status === "ativo"));
  const subcategorias = ordenarPorNome(db.subcategorias.filter((s) => s.categoriaId === categoriaId && s.status === "ativo"));
  const [origemTipo, origemId] = origem ? origem.split(":") : ["", ""];

  const total = totalOS({ itens });
  const nParcelas = Math.max(1, Number(parcelas) || 1);
  const itensValidos = itens.filter((i) => i.item.trim() && totalItemOS(i) > 0);
  const podeSalvar = veiculoId && data && itensValidos.length > 0;
  const podeLancar = podeSalvar && origemTipo && vencimento && total > 0;
  const podeRegistrar = podeSalvar && total > 0;

  const atualizarItem = (id, campo, valor) => setItens((arr) => arr.map((i) => i.id === id ? { ...i, [campo]: valor } : i));
  const removerItem = (id) => setItens((arr) => arr.length > 1 ? arr.filter((i) => i.id !== id) : [novoItemOS()]);

  const escolherOrigem = (valor) => {
    setOrigem(valor);
    const [tp, id] = valor.split(":");
    if (tp === "cartao") {
      const cartao = cartoesAtivos.find((c) => c.id === id);
      const venc = cartao ? proximaDataDoMes(cartao.diaVencimento) : null;
      if (venc) setVencimento(venc);
      setJaPaga(false);
    } else if (tp === "conta") {
      setVencimento(data);
    }
  };

  const montar = () => ({
    id: osId, veiculoId, tipo, data, km, anexos, semFinanceiro, lembretesRealizados: lembretesRealizados.filter((id) => ((db.veiculos || []).find((v) => v.id === veiculoId)?.lembretes || []).some((l) => l.id === id)), oficina: oficina.trim(), observacao: observacao.trim(),
    itens: itensValidos.map((i) => ({ ...i, item: i.item.trim(), descricao: i.descricao.trim(), qtd: Number(i.qtd) || 0, precoUnit: Number(i.precoUnit) || 0 })),
    pagamento: { origemTipo, origemId, parcelas: nParcelas, vencimento, categoriaId: categoriaId || null, subcategoriaId: subcategoriaId || null, jaPaga: !semFinanceiro && origemTipo === "conta" && jaPaga }
  });

  const numeroExibido = dado ? dado.numero : proximoNumero;
  const sugestoes = SUGESTOES_ITEM_OS[tipo] || [];
  const transacoesGeradas = dado ? (db.transacoes || []).filter((tx) => tx.osId === dado.id) : [];
  const [gerandoPdf, setGerandoPdf] = useState(false);
  const exportarPdf = async () => {
    setGerandoPdf(true);
    try {
      await gerarPdfOS({
        os: { ...montar(), numero: numeroExibido, status: dado?.status || "aberta" },
        veiculo: (db.veiculos || []).find((v) => v.id === veiculoId),
        origemNome: origemTipo === "cartao" ? cartoesAtivos.find((c) => c.id === origemId)?.nome || (db.cartoes || []).find((c) => c.id === origemId)?.nome : db.contas.find((c) => c.id === origemId)?.nomeConta,
        origemTipo,
        categoriaNome: db.categorias.find((c) => c.id === categoriaId)?.nome,
        subcategoriaNome: db.subcategorias.find((sc) => sc.id === subcategoriaId)?.nome,
        transacoes: transacoesGeradas
      });
    } catch (err) {
      console.error("Falha ao gerar PDF da OS:", err);
      alert("Não foi possível gerar o PDF da OS. Tente novamente.");
    } finally {
      setGerandoPdf(false);
    }
  };

  return (
    <ModalShell t={t} maxWidth={760} title={
      <span style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
        <span className="mono">{fmtNumeroOS(numeroExibido)}</span>
        <span style={{ fontSize: 12, fontWeight: 600, color: t.textMuted }}>{dado ? "Ordem de serviço" : "Nova ordem de serviço"}</span>
        {dado && <span style={{ fontSize: 11, fontWeight: 700, color: STATUS_OS[dado.status].cor(t), background: `${STATUS_OS[dado.status].cor(t)}1A`, padding: "2px 8px", borderRadius: 6 }}>{STATUS_OS[dado.status].label}</span>}
      </span>
    } onClose={fechar}>
        {/* Tipo: em OS lançada ainda dá para alternar Manutenção ⇄ Acessório (aplica na hora, inclusive nas despesas) */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 8, marginBottom: 12 }}>
          {TIPOS_OS.map((op) => (
            <button key={op} type="button" disabled={somenteLeitura && !(tipoTrocavelAposLancar && op !== "Documento")} onClick={() => { if (op === tipo) return; if (somenteLeitura) onMoverTipoOS(dado, op); setTipo(op); }} style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 6, padding: "9px 0", borderRadius: 9, border: `1px solid ${tipo === op ? t.primary : t.border}`, background: tipo === op ? `${t.primary}18` : "transparent", color: tipo === op ? t.primary : t.text, fontWeight: 600, fontSize: 13 }}>
              {op === "Documento" ? <FileText size={14} /> : op === "Acessório" ? <Package size={14} /> : <Wrench size={14} />}{op}
            </button>
          ))}
        </div>
      <fieldset disabled={somenteLeitura} style={{ border: "none", padding: 0, margin: 0, minWidth: 0 }}>

        <div className="os-grid-cab" style={{ display: "grid", gridTemplateColumns: "minmax(0,1.4fr) minmax(0,1fr) minmax(0,0.8fr)", gap: 10 }}>
          <Field label="Veículo" t={t} icon={<Car size={14} />}>
            <select value={veiculoId} onChange={(e) => trocarVeiculo(e.target.value)} style={selectStyle(t)}>
              <option value="">Selecione</option>
              {veiculosAtivos.map((v) => <option key={v.id} value={v.id}>{v.nome}{v.ano ? ` (${v.ano})` : ""}</option>)}
            </select>
          </Field>
          <Field label="Data da OS" t={t} icon={<Calendar size={14} />}>
            <input type="date" value={data} onChange={(e) => setData(e.target.value)} style={inputStyle(t)} />
          </Field>
          <Field label={tipo === "Documento" ? "Km (opcional)" : "Km atual"} t={t} icon={<Gauge size={14} />}>
            <input inputMode="numeric" value={km} onChange={(e) => setKm(e.target.value.replace(/\D/g, ""))} style={inputStyle(t)} placeholder="0" />
          </Field>
        </div>
      </fieldset>
        {/* Fica fora do bloco bloqueado: Oficina/fornecedor pode ser corrigida depois de lançada e reflete nas despesas da OS */}
        <Field label={tipo === "Documento" ? "Órgão / fornecedor (opcional)" : "Oficina / fornecedor (opcional)"} t={t} icon={<Wrench size={14} />}>
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <input value={oficina} disabled={somenteLeitura && dado?.status === "cancelada"} onChange={(e) => setOficina(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)", flex: 1 }} placeholder={tipo === "Documento" ? "EX: DETRAN-SP, SEGURADORA…" : "EX: AUTO CENTER SILVA"} />
            {somenteLeitura && dado?.status !== "cancelada" && oficina.trim() !== (dado?.oficina || "").trim() && (
              <button type="button" onClick={() => onAtualizarOficina(dado.id, oficina)} style={{ ...btnPrimary(t), padding: "8px 12px", fontSize: 12.5, whiteSpace: "nowrap" }}>
                {dado?.status === "lancada" ? "Atualizar OS e despesas" : "Salvar"}
              </button>
            )}
          </div>
        </Field>
      <fieldset disabled={somenteLeitura} style={{ border: "none", padding: 0, margin: 0, minWidth: 0 }}>

        {/* ---------- ITENS ---------- */}
        <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, margin: "6px 0 8px", display: "flex", alignItems: "center", gap: 6 }}><ClipboardList size={14} /> Itens da OS</div>
        <div style={{ border: `1px solid ${t.border}`, borderRadius: 10, overflow: "hidden" }}>
          <div className="os-item-row os-item-head" style={{ background: t.surfaceAlt, color: t.textMuted, fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.3 }}>
            <div>Item</div><div>Descrição</div><div style={{ textAlign: "center" }}>Qtd</div><div style={{ textAlign: "right" }}>Preço unit.</div><div style={{ textAlign: "right" }}>Total</div><div />
          </div>
          {itens.map((it, idx) => (
            <div key={it.id} className="os-item-row" style={{ borderTop: idx === 0 ? "none" : `1px solid ${t.border}` }}>
              <div className="os-cell" data-label="Item">
                <input list={`sug-os-${tipo}`} value={it.item} onChange={(e) => atualizarItem(it.id, "item", e.target.value)} placeholder="Ex: Óleo do motor" style={celInput(t)} />
              </div>
              <div className="os-cell" data-label="Descrição">
                <input value={it.descricao} onChange={(e) => atualizarItem(it.id, "descricao", aplicaCaixa(e.target.value))} placeholder="MARCA, ESPECIFICAÇÃO…" style={{ ...celInput(t), textTransform: "var(--tt-input)" }} />
              </div>
              <div className="os-cell" data-label="Qtd">
                <input inputMode="decimal" value={it.qtd} onChange={(e) => atualizarItem(it.id, "qtd", e.target.value.replace(",", ".").replace(/[^\d.]/g, ""))} style={{ ...celInput(t), textAlign: "center" }} />
              </div>
              <div className="os-cell" data-label="Preço unit.">
                <CelMoeda t={t} valor={it.precoUnit} onChange={(v) => atualizarItem(it.id, "precoUnit", v)} />
              </div>
              <div className="os-cell mono" data-label="Total" style={{ textAlign: "right", fontWeight: 700, fontSize: 13, paddingRight: 4 }}>{fmtBRL(totalItemOS(it))}</div>
              <div className="os-cell os-cell-acao">
                {!somenteLeitura && <IconBtn t={t} title="Remover item" danger onClick={() => removerItem(it.id)}><Trash2 size={12} /></IconBtn>}
              </div>
            </div>
          ))}
          <datalist id={`sug-os-${tipo}`}>{sugestoes.map((s) => <option key={s} value={s} />)}</datalist>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "10px 12px", borderTop: `1px solid ${t.border}`, background: t.surfaceAlt, gap: 10, flexWrap: "wrap" }}>
            {!somenteLeitura ? (
              <button type="button" onClick={() => setItens((arr) => [...arr, novoItemOS()])} style={{ display: "flex", alignItems: "center", gap: 5, background: "none", border: "none", color: t.primary, fontSize: 12.5, fontWeight: 700, padding: 0 }}>
                <Plus size={14} /> Adicionar item
              </button>
            ) : <span />}
            <div style={{ display: "flex", alignItems: "baseline", gap: 10 }}>
              <span style={{ fontSize: 12, color: t.textMuted, fontWeight: 600 }}>TOTAL DA OS</span>
              <span className="mono" style={{ fontSize: 20, fontWeight: 800, color: t.danger }}>{fmtBRL(total)}</span>
            </div>
          </div>
        </div>

        <div style={{ height: 12 }} />
        <Field label="Observações (opcional)" t={t} icon={<StickyNote size={14} />}>
          <input value={observacao} onChange={(e) => setObservacao(aplicaCaixa(e.target.value))} style={{ ...inputStyle(t), textTransform: "var(--tt-input)" }} placeholder="EX: PRÓXIMA TROCA COM 10.000 KM" />
        </Field>
        <div style={{ height: 4 }} />

        {/* ---------- PAGAMENTO ---------- */}
        <div style={{ background: t.surfaceAlt, border: `1px solid ${t.border}`, borderRadius: 12, padding: "14px 14px 2px", marginTop: 4 }}>
          <div style={{ fontSize: 12.5, fontWeight: 700, color: t.textMuted, marginBottom: 10, display: "flex", alignItems: "center", gap: 6 }}><Wallet size={14} /> Pagamento</div>
          <label style={{ display: "flex", alignItems: "flex-start", gap: 9, padding: "10px 12px", marginBottom: 12, borderRadius: 10, cursor: somenteLeitura ? "default" : "pointer", border: `1px solid ${semFinanceiro ? "#7C5CC4" : t.border}`, background: semFinanceiro ? "#7C5CC41A" : t.surface }}>
            <input type="checkbox" checked={semFinanceiro} onChange={(e) => setSemFinanceiro(e.target.checked)} style={{ marginTop: 2 }} />
            <span>
              <span style={{ display: "block", fontSize: 13, fontWeight: 700, color: t.text }}>Esta OS não gera contas a pagar</span>
              <span style={{ display: "block", fontSize: 11.5, color: t.textMuted, marginTop: 2 }}>Use quando o serviço já foi pago/lançado por fora e você só quer guardar o que foi feito no carro.</span>
            </span>
          </label>
          {semFinanceiro ? (
            <div style={{ marginBottom: 12 }}>
              <Field label="Pago com (opcional, só informativo)" t={t} icon={origemTipo === "cartao" ? <CreditCard size={14} /> : <Wallet size={14} />}>
                <select value={origem} onChange={(e) => setOrigem(e.target.value)} style={selectStyle(t)}>
                  <option value="">Não informar</option>
                  {contasAtivas.length > 0 && <optgroup label="Contas">{contasAtivas.map((c) => <option key={c.id} value={`conta:${c.id}`}>{c.nomeConta}</option>)}</optgroup>}
                  {cartoesAtivos.length > 0 && <optgroup label="Cartões de crédito">{cartoesAtivos.map((c) => <option key={c.id} value={`cartao:${c.id}`}>{c.nome}</option>)}</optgroup>}
                </select>
              </Field>
              <div style={{ fontSize: 12.5, color: t.text, display: "flex", alignItems: "center", gap: 6 }}>
                <Ban size={13} color="#7C5CC4" /> <span><strong>Nenhuma despesa</strong> será criada em Transações — a OS fica só no histórico do veículo{total > 0 ? <> (<strong className="mono">{fmtBRL(total)}</strong> entra nos gastos do veículo)</> : ""}.</span>
              </div>
            </div>
          ) : (<>
          <div className="os-grid-pg" style={{ display: "grid", gridTemplateColumns: "minmax(0,1.4fr) minmax(0,0.8fr) minmax(0,1fr)", gap: 10 }}>
            <Field label="Pagar com" t={t} icon={origemTipo === "cartao" ? <CreditCard size={14} /> : <Wallet size={14} />}>
              <select value={origem} onChange={(e) => escolherOrigem(e.target.value)} style={selectStyle(t)}>
                <option value="">Selecione conta ou cartão</option>
                {contasAtivas.length > 0 && <optgroup label="Contas">{contasAtivas.map((c) => <option key={c.id} value={`conta:${c.id}`}>{c.nomeConta}</option>)}</optgroup>}
                {cartoesAtivos.length > 0 && <optgroup label="Cartões de crédito">{cartoesAtivos.map((c) => <option key={c.id} value={`cartao:${c.id}`}>{c.nome}</option>)}</optgroup>}
              </select>
            </Field>
            <Field label="Parcelas" t={t} icon={<Repeat size={14} />}>
              <input type="number" min="1" max="36" value={parcelas} onChange={(e) => setParcelas(e.target.value)} style={inputStyle(t)} />
            </Field>
            <Field label={nParcelas > 1 ? "1º vencimento" : "Vencimento"} t={t} icon={<CalendarClock size={14} />}>
              <input type="date" value={vencimento} onChange={(e) => setVencimento(e.target.value)} style={inputStyle(t)} />
            </Field>
          </div>
          <div className="os-grid-pg2" style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr) minmax(0,1fr)", gap: 10 }}>
            <Field label="Categoria" t={t} icon={<Tags size={14} />}>
              <select value={categoriaId || ""} onChange={(e) => { setCategoriaId(e.target.value); setSubcategoriaId(""); }} style={selectStyle(t)}>
                <option value="">Sem categoria</option>
                {categorias.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
              </select>
            </Field>
            <Field label="Subcategoria" t={t} icon={<Tags size={14} />}>
              <select value={subcategoriaId} onChange={(e) => setSubcategoriaId(e.target.value)} disabled={!categoriaId} style={{ ...selectStyle(t), opacity: categoriaId ? 1 : 0.5 }}>
                <option value="">{categoriaId ? "Sem subcategoria" : "Selecione a categoria"}</option>
                {subcategorias.map((s) => <option key={s.id} value={s.id}>{s.nome}</option>)}
              </select>
            </Field>
          </div>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
            <span style={{ fontSize: 12.5, color: t.text }}>
              {total > 0 ? (nParcelas > 1 ? <>Vai gerar <strong>{nParcelas} despesas</strong> de <strong className="mono">{fmtBRL(total / nParcelas)}</strong> em Transações</> : <>Vai gerar <strong>1 despesa</strong> de <strong className="mono">{fmtBRL(total)}</strong> em Transações</>) : <span style={{ color: t.textMuted }}>Adicione itens para calcular o total.</span>}
            </span>
            {origemTipo === "conta" && (
              <label style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12.5, fontWeight: 600, cursor: "pointer" }}>
                <input type="checkbox" checked={jaPaga} onChange={(e) => setJaPaga(e.target.checked)} /> {nParcelas > 1 ? "1ª parcela já paga" : "Já foi paga"}
              </label>
            )}
          </div>
          </>)}
        </div>
      </fieldset>

      {tipo === "Manutenção" && dado?.status !== "cancelada" && (
        <LembretesRealizadosOS t={t} veiculo={(db.veiculos || []).find((v) => v.id === veiculoId)} selecionados={lembretesRealizados} km={km} onChange={mudarLembretes} />
      )}

      <AnexosOS t={t} osId={osId} anexos={anexos} onChange={mudarAnexos} />

      {somenteLeitura && transacoesGeradas.length > 0 && (
        <div style={{ marginTop: 14, fontSize: 12, color: t.textMuted }}>
          <div style={{ fontWeight: 700, marginBottom: 6, display: "flex", alignItems: "center", gap: 6 }}><Receipt size={13} /> Despesas geradas em Transações</div>
          {transacoesGeradas.map((tx) => (
            <div key={tx.id} style={{ display: "flex", justifyContent: "space-between", gap: 8, padding: "5px 0", borderBottom: `1px dashed ${t.border}` }}>
              <span>{tx.parcelaTotal > 1 ? `Parcela ${tx.parcelaAtual}/${tx.parcelaTotal}` : "À vista"} · venc. {dataBR(tx.data)}</span>
              <span className="mono" style={{ color: tx.status === "cancelado" ? t.textMuted : t.text, textDecoration: tx.status === "cancelado" ? "line-through" : "none" }}>{fmtBRL(tx.valor)} · {tx.status === "concluido" ? "paga" : tx.status === "cancelado" ? "cancelada" : "pendente"}</span>
            </div>
          ))}
        </div>
      )}

      <div style={{ display: "flex", gap: 10, marginTop: 16, flexWrap: "wrap" }}>
        {!somenteLeitura && (
          <>
            <button disabled={!podeSalvar} onClick={() => onSalvar(montar(), false)} style={{ ...btnGhost(t), flex: 1, minWidth: 150, padding: "10px 12px", fontWeight: 600, opacity: podeSalvar ? 1 : 0.5 }}>
              <Check size={14} /> Salvar OS (aberta)
            </button>
            {semFinanceiro ? (
              <button disabled={!podeRegistrar} onClick={() => onSalvar(montar(), true)} style={{ ...btnPrimary(t), background: "#7C5CC4", flex: 1.4, minWidth: 190, justifyContent: "center", opacity: podeRegistrar ? 1 : 0.5 }}>
                <ClipboardList size={15} /> Registrar sem despesa
              </button>
            ) : (
              <button disabled={!podeLancar} onClick={() => onSalvar(montar(), true)} style={{ ...btnPrimary(t), flex: 1.4, minWidth: 190, justifyContent: "center", opacity: podeLancar ? 1 : 0.5 }}>
                <Receipt size={15} /> Lançar despesa {total > 0 ? fmtBRL(total) : ""}
              </button>
            )}
          </>
        )}
        <button disabled={!podeSalvar || gerandoPdf} onClick={exportarPdf} title="Baixar esta OS em PDF" style={{ ...btnGhost(t), minWidth: 130, padding: "10px 12px", fontWeight: 600, opacity: podeSalvar ? 1 : 0.5 }}>
          {gerandoPdf ? <Loader2 size={14} className="spin" /> : <Download size={14} />} Exportar PDF
        </button>
        {dado && dado.status !== "cancelada" && (
          <button onClick={() => setConfirmarCancelar(true)} style={{ ...btnGhost(t), color: t.danger, minWidth: 120 }}><Ban size={14} /> Cancelar OS</button>
        )}
        {dado && (
          <button onClick={() => { setTextoExcluir(""); setConfirmarExcluir(true); }} title="Excluir esta OS definitivamente" style={{ ...btnGhost(t), color: t.danger, minWidth: 110 }}><Trash2 size={14} /> Excluir OS</button>
        )}
      </div>
      {!somenteLeitura && !semFinanceiro && !podeLancar && podeSalvar && <p style={{ fontSize: 11, color: t.textMuted, marginTop: 8 }}>Escolha a conta ou cartão de pagamento para lançar a despesa. Enquanto isso, dá pra salvar a OS como aberta.</p>}

      {confirmarExcluir && (() => {
        const txDaOS = (db.transacoes || []).filter((tx) => tx.osId === dado.id);
        const pagas = txDaOS.filter((tx) => tx.status === "concluido").length;
        const liberado = textoExcluir.trim().toLowerCase() === "excluir";
        return (
          <ModalShell t={t} title={`Excluir ${fmtNumeroOS(dado.numero)}?`} onClose={() => setConfirmarExcluir(false)}>
            <div style={{ display: "flex", justifyContent: "center", marginBottom: 12 }}>
              <div style={{ width: 46, height: 46, borderRadius: "50%", background: `${t.danger}18`, display: "flex", alignItems: "center", justifyContent: "center" }}>
                <Trash2 size={21} color={t.danger} />
              </div>
            </div>
            <p style={{ fontSize: 13, marginBottom: 8, lineHeight: 1.5 }}>
              A OS de <strong className="mono">{fmtBRL(totalOS(dado))}</strong> será apagada <strong>permanentemente</strong>. Não tem como desfazer.
            </p>
            <ul style={{ fontSize: 12, color: t.textMuted, margin: "0 0 14px", paddingLeft: 18, lineHeight: 1.6 }}>
              {txDaOS.length > 0 && <li>{txDaOS.length} despesa(s) gerada(s) por ela sairão de Transações{pagas > 0 ? <> — <strong style={{ color: t.danger }}>{pagas} já paga(s)</strong>, o que muda o saldo da conta/fatura</> : ""}.</li>}
              {dado.anexos?.length > 0 && <li>{dado.anexos.length} anexo(s) (nota fiscal/fotos) serão apagados.</li>}
              <li>A exclusão fica registrada na Auditoria.</li>
            </ul>
            <label style={{ display: "block", fontSize: 12.5, fontWeight: 600, marginBottom: 6 }}>Digite <strong style={{ color: t.danger }}>excluir</strong> para confirmar:</label>
            <input autoFocus value={textoExcluir} onChange={(e) => setTextoExcluir(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter" && liberado) onExcluirOS(dado); }} placeholder="excluir" style={{ ...celInput(t), padding: "9px 10px", fontSize: 13.5, marginBottom: 16, borderColor: liberado ? t.danger : t.border }} />
            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={() => setConfirmarExcluir(false)} style={{ ...btnGhost(t), flex: 1 }}>Voltar</button>
              <button disabled={!liberado} onClick={() => onExcluirOS(dado)} style={{ ...btnPrimary(t), flex: 1, justifyContent: "center", background: t.danger, opacity: liberado ? 1 : 0.45 }}><Trash2 size={14} /> Excluir</button>
            </div>
          </ModalShell>
        );
      })()}

      {confirmarCancelar && (
        <ModalShell t={t} title={`Cancelar ${fmtNumeroOS(dado.numero)}?`} onClose={() => setConfirmarCancelar(false)}>
          <p style={{ fontSize: 13, marginBottom: 16 }}>
            {dado.status === "lancada" ? "As despesas ainda pendentes geradas por esta OS serão canceladas em Transações. Parcelas já pagas continuam registradas." : "A OS ficará marcada como cancelada e não entra nos totais do veículo."}
          </p>
          <div style={{ display: "flex", gap: 10 }}>
            <button onClick={() => setConfirmarCancelar(false)} style={{ ...btnGhost(t), flex: 1 }}>Voltar</button>
            <button onClick={() => onCancelarOS(dado)} style={{ ...btnPrimary(t), flex: 1, justifyContent: "center", background: t.danger }}><Ban size={14} /> Cancelar OS</button>
          </div>
        </ModalShell>
      )}
    </ModalShell>
  );
}

const celInput = (t) => ({ width: "100%", minWidth: 0, border: `1px solid ${t.border}`, borderRadius: 7, padding: "7px 8px", background: t.surface, color: t.text, fontSize: 12.5, outline: "none" });

function CelMoeda({ t, valor, onChange }) {
  const centavos = Math.round((Number(valor) || 0) * 100);
  const display = (centavos / 100).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const handle = (e) => {
    const digits = e.target.value.replace(/\D/g, "").replace(/^0+(?=\d)/, "");
    onChange(digits === "" ? 0 : parseInt(digits, 10) / 100);
  };
  return <input inputMode="numeric" value={display} onChange={handle} style={{ ...celInput(t), textAlign: "right" }} className="mono" />;
}

const AuditoriaView = React.memo(function AuditoriaView({ t, db }) {
  return (
    <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
      <SectionTitle t={t} title="Trilha de Auditoria" icon={HistoryIcon} />
      {db.auditoria.length === 0 ? (
        <EmptyState t={t} text="Nenhuma operação registrada ainda. Toda criação, edição e exclusão lógica de categorias e subcategorias aparecerá aqui." />
      ) : (
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
            <thead>
              <tr style={{ color: t.textMuted, textAlign: "left" }}>
                <th style={thStyle}>Data</th><th style={thStyle}>Usuário</th><th style={thStyle}>Operação</th><th style={thStyle}>Entidade</th><th style={thStyle}>Detalhe</th>
              </tr>
            </thead>
            <tbody>
              {db.auditoria.map((a) => (
                <tr key={a.id}>
                  <td className="mono" style={tdStyle(t)}>{new Date(a.data).toLocaleString("pt-BR")}</td>
                  <td style={tdStyle(t)}>{a.usuario}</td>
                  <td style={tdStyle(t)}><OperTag t={t} op={a.tipoOperacao} /></td>
                  <td style={tdStyle(t)}>{a.entidade}</td>
                  <td style={tdStyle(t)}>{a.detalhe}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
});
function OperTag({ t, op }) {
  const colors = { "criação": t.primary, "edição": t.accent, "exclusão": t.danger };
  const c = colors[op] || t.textMuted;
  return <span style={{ background: `${c}18`, color: c, padding: "2px 8px", borderRadius: 6, fontWeight: 600, fontSize: 11 }}>{op}</span>;
}

/* ============================================================
   CONFIGURAÇÕES
   ============================================================ */
function excelSerialToISO(serial) {
  const date = new Date(Math.round((serial - 25569) * 86400 * 1000));
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}
function parseDataCelula(v) {
  if (v instanceof Date && !isNaN(v)) {
    return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, "0")}-${String(v.getDate()).padStart(2, "0")}`;
  }
  if (typeof v === "number") return excelSerialToISO(v);
  if (typeof v === "string") {
    const s = v.trim();
    let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
    m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
    if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
  }
  return null;
}
function parseValorCelula(v) {
  if (typeof v === "number") return v;
  if (typeof v === "string") {
    let s = v.replace(/[^\d,.\-]/g, "");
    if (s.includes(",")) s = s.replace(/\./g, "").replace(",", ".");
    const n = parseFloat(s);
    return isNaN(n) ? 0 : n;
  }
  return 0;
}

/* ============================================================
   IMPORTAÇÃO DA PLANILHA MODELO — despesas e receitas (À vista, Parcelada, Fixa), com conta/cartão, categoria e subcategoria
   Colunas: Tipo | Descrição | Valor | Multa/juros | Data (1º vencimento) | Lançamento | Quantidade | Conta | Cartão | Categoria | Subcategoria | Já pago?
   ============================================================ */
const semAcento = (s) => String(s ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim().toUpperCase();

/* Data da célula → AAAA-MM-DD. Número = serial do Excel (lido em UTC, sem deslocar o dia por fuso horário). */
function dataImportISO(v) {
  const monta = (a, m, d) => {
    const dt = new Date(Date.UTC(a, m - 1, d));
    if (a < 2000 || a > 2100 || dt.getUTCFullYear() !== a || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
    return `${a}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
  };
  if (typeof v === "number" && isFinite(v)) {
    const dt = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
    return monta(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
  }
  if (v instanceof Date && !isNaN(v)) return monta(v.getFullYear(), v.getMonth() + 1, v.getDate());
  if (typeof v === "string") {
    const s = v.trim();
    let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
    if (m) return monta(Number(m[3]), Number(m[2]), Number(m[1]));
    m = s.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})$/);
    if (m) return monta(Number(m[1]), Number(m[2]), Number(m[3]));
  }
  return null;
}

const chaveDuplicidadeTx = (tx) => `${tx.tipo}|${semAcento(tx.descricao)}|${Math.round((Number(tx.valor) || 0) * 100)}|${tx.data}|${tx.origemId || ""}`;

/* Lançamentos gerados por uma linha válida — mesmas regras do formulário "Nova Transação" */
function gerarTransacoesLinhaModelo(L, importacaoId) {
  const hoje = hojeISO();
  const baixaISO = L.data <= hoje ? L.data : hoje;
  const pago = !!L.jaPago && L.origemTipo === "conta";
  const comum = { origemTipo: L.origemTipo, origemId: L.origemId, categoriaId: L.categoriaId, subcategoriaId: L.subcategoriaId || null, importacaoId };
  const baixa = (i) => (i === 0 && pago ? { status: "concluido", dataBaixa: baixaISO, contaPagamentoId: L.origemId } : { status: "pendente", dataBaixa: null, contaPagamentoId: null });

  if (L.tipo === "Despesa" && L.modo === "fixa") {
    const { transacoes } = gerarDespesaFixa({ descricao: L.descricao, valor: L.valor, data: L.data, mesesFixa: L.qtd, ...comum, statusInicial: pago ? "concluido" : "pendente", dataBaixa: pago ? baixaISO : null, contaPagamentoId: pago ? L.origemId : null });
    return transacoes.map((tx) => ({ ...tx, importacaoId }));
  }
  if (L.tipo === "Despesa") {
    const n = L.modo === "parcelada" ? L.qtd : 1;
    const total = Math.round((L.valor + (n === 1 ? L.multa : 0)) * 100) / 100;
    const grupoId = uid();
    const valorParcela = Math.round((total / n) * 100) / 100;
    let acumulado = 0;
    return Array.from({ length: n }, (_, i) => {
      const valor = i === n - 1 ? Math.round((total - acumulado) * 100) / 100 : valorParcela;
      acumulado += valorParcela;
      return {
        id: uid(), tipo: "Despesa", descricao: n > 1 ? `${L.descricao} (${i + 1}/${n})` : L.descricao,
        valor, data: addMonthsISO(L.data, i), ...comum,
        parcelaAtual: i + 1, parcelaTotal: n, grupoParcelamento: grupoId,
        ...(n === 1 && L.multa > 0 ? { multaJuros: L.multa } : {}),
        dataInclusao: null, dataRecebimento: null, ...baixa(i)
      };
    });
  }
  // Receita (À vista = única; Fixa = mensal, mesmo valor)
  const n = L.modo === "fixa" ? L.qtd : 1;
  const grupoId = uid();
  return Array.from({ length: n }, (_, i) => ({
    id: uid(), tipo: "Receita", descricao: n > 1 ? `${L.descricao} (${i + 1}/${n})` : L.descricao,
    valor: L.valor, data: addPeriodoISO(L.data, i, "Mensal"), ...comum,
    recorrencia: n > 1 ? "Mensal" : "Única", ocorrenciaAtual: i + 1, ocorrenciaTotal: n, grupoParcelamento: grupoId,
    dataInclusao: hoje, dataRecebimento: addPeriodoISO(L.data, i, "Mensal"), ...baixa(i)
  }));
}

/* Lê a matriz da planilha (linha 1 = cabeçalho) e valida linha a linha contra o que está cadastrado */
function analisarPlanilhaModelo(db, matriz) {
  if (!matriz || matriz.length < 2) return { erroGeral: "A planilha está vazia.", linhas: [] };
  const cab = matriz[0].map(semAcento);
  const achar = (...nomes) => cab.findIndex((h) => nomes.some((n) => h === n || h.startsWith(n)));
  const col = {
    tipo: achar("TIPO"), descricao: achar("DESCRICAO"), valor: achar("VALOR"), multa: achar("MULTA"),
    data: achar("DATA", "VENCIMENTO"), lancamento: achar("LANCAMENTO"), qtd: achar("QUANTIDADE", "QTD"),
    conta: achar("CONTA"), cartao: achar("CARTAO"), categoria: achar("CATEGORIA"), subcategoria: achar("SUBCATEGORIA"), pago: achar("JA PAGO", "PAGO")
  };
  const faltando = [["tipo", "Tipo"], ["descricao", "Descrição"], ["valor", "Valor"], ["data", "Data"], ["categoria", "Categoria"]].filter(([k]) => col[k] < 0).map(([, n]) => n);
  if (faltando.length) return { erroGeral: `Não encontrei a(s) coluna(s): ${faltando.join(", ")}. Use a planilha modelo (aba "Lançamentos", cabeçalho na linha 1).`, linhas: [] };

  const contas = (db.contas || []).filter((c) => c.status === "ativo");
  const cartoes = (db.cartoes || []).filter((c) => c.status === "ativo");
  const cats = (db.categorias || []).filter((c) => c.status === "ativo" && !ehCategoriaSistema(c));
  const subs = (db.subcategorias || []).filter((s) => s.status === "ativo");
  const existentes = new Set((db.transacoes || []).filter((tx) => tx.status !== "cancelado").map(chaveDuplicidadeTx));
  const nomesDe = (lista, campo) => lista.slice(0, 8).map((x) => x[campo]).join(", ");
  const vistas = new Set();
  const linhas = [];

  for (let i = 1; i < matriz.length; i++) {
    const row = matriz[i];
    if (row.every((c) => c === "" || c == null)) continue;
    const get = (k) => (col[k] >= 0 ? row[col[k]] : "");
    const txt = (k) => String(get(k) ?? "").trim();
    const descBruta = txt("descricao");
    if (semAcento(descBruta).startsWith("(EXEMPLO)")) continue;

    const L = { linha: i + 1, erros: [], avisos: [], descricao: aplicaCaixa(descBruta), duplicada: false };
    const tp = semAcento(txt("tipo"));
    L.tipo = tp.startsWith("DESP") ? "Despesa" : tp.startsWith("REC") ? "Receita" : null;
    if (!L.tipo) L.erros.push("Tipo deve ser Despesa ou Receita");
    if (!descBruta) L.erros.push("Descrição vazia");
    L.valor = parseValorCelula(get("valor"));
    if (!(L.valor > 0)) L.erros.push("Valor inválido");
    L.data = dataImportISO(get("data"));
    if (!L.data) L.erros.push("Data inválida (use dd/mm/aaaa)");

    const lc = semAcento(txt("lancamento")).replace(/ /g, "");
    L.modo = lc === "" || lc === "AVISTA" ? "vista" : lc.startsWith("PARCEL") ? "parcelada" : (lc.startsWith("FIX") || lc.startsWith("RECOR") || lc === "MENSAL") ? "fixa" : null;
    if (!L.modo) L.erros.push("Lançamento deve ser À vista, Parcelada ou Fixa");
    const qtdBruta = txt("qtd");
    const qtdNum = qtdBruta === "" ? null : Math.round(Number(String(qtdBruta).replace(",", ".")));
    if (L.modo === "parcelada") {
      if (L.tipo === "Receita") L.erros.push("Receita não pode ser parcelada (use Fixa)");
      else if (!qtdNum || qtdNum < 2 || qtdNum > 36) L.erros.push("Parcelada precisa de Quantidade entre 2 e 36");
    }
    if (L.modo === "fixa" && qtdNum != null && (!(qtdNum >= 2) || qtdNum > 60)) L.erros.push("Fixa precisa de Quantidade entre 2 e 60 (vazio = 12)");
    L.qtd = L.modo === "fixa" ? (qtdNum || 12) : L.modo === "parcelada" ? qtdNum : 1;

    L.multa = txt("multa") !== "" ? parseValorCelula(get("multa")) : 0;
    if (L.multa < 0) L.erros.push("Multa/juros não pode ser negativa");
    if (L.multa > 0 && (L.tipo !== "Despesa" || L.modo !== "vista")) { L.avisos.push("Multa/juros ignorada (só vale para despesa à vista)"); L.multa = 0; }

    const nomeConta = txt("conta"), nomeCartao = txt("cartao");
    if (nomeConta && nomeCartao) L.erros.push("Informe Conta OU Cartão, não os dois");
    else if (!nomeConta && !nomeCartao) L.erros.push(L.tipo === "Receita" ? "Informe a Conta" : "Informe a Conta ou o Cartão");
    else if (nomeCartao) {
      if (L.tipo === "Receita") L.erros.push("Receita só aceita Conta");
      else {
        const c = cartoes.find((x) => semAcento(x.nome) === semAcento(nomeCartao));
        if (!c) L.erros.push(`Cartão "${nomeCartao}" não encontrado${cartoes.length ? ` (cadastrados: ${nomesDe(cartoes, "nome")})` : ""}`);
        else { L.origemTipo = "cartao"; L.origemId = c.id; L.origemNome = c.nome; }
      }
    } else {
      const c = contas.find((x) => semAcento(x.nomeConta) === semAcento(nomeConta));
      if (!c) L.erros.push(`Conta "${nomeConta}" não encontrada${contas.length ? ` (cadastradas: ${nomesDe(contas, "nomeConta")})` : ""}`);
      else { L.origemTipo = "conta"; L.origemId = c.id; L.origemNome = c.nomeConta; }
    }

    const nomeCat = txt("categoria");
    if (!nomeCat) L.erros.push("Informe a Categoria");
    else if (L.tipo) {
      const cat = cats.find((c) => c.tipo === L.tipo && semAcento(c.nome) === semAcento(nomeCat));
      if (!cat) {
        const outra = cats.find((c) => semAcento(c.nome) === semAcento(nomeCat));
        L.erros.push(outra ? `Categoria "${nomeCat}" é de ${outra.tipo.toLowerCase()}, não de ${L.tipo.toLowerCase()}` : `Categoria "${nomeCat}" não encontrada`);
      } else {
        L.categoriaId = cat.id; L.categoriaNome = cat.nome;
        const nomeSub = txt("subcategoria");
        if (nomeSub) {
          const sub = subs.find((s) => s.categoriaId === cat.id && semAcento(s.nome) === semAcento(nomeSub));
          if (!sub) L.erros.push(`Subcategoria "${nomeSub}" não encontrada em ${cat.nome}`);
          else L.subcategoriaId = sub.id;
        }
      }
    }

    L.jaPago = ["SIM", "S", "X", "1", "TRUE", "PAGO", "RECEBIDO"].includes(semAcento(txt("pago")));
    if (L.jaPago && L.origemTipo === "cartao") L.erros.push('Cartão não aceita "Já pago?" — pague pela fatura');

    if (!L.erros.length) {
      const prev = gerarTransacoesLinhaModelo(L, "previa");
      L.qtdLancamentos = prev.length;
      L.totalGerado = Math.round(prev.reduce((s, tx) => s + (Number(tx.valor) || 0), 0) * 100) / 100;
      const chaves = prev.map(chaveDuplicidadeTx);
      if (existentes.has(chaves[0])) { L.duplicada = true; L.avisos.push("Já existe um lançamento igual — ignorada"); }
      else if (vistas.has(chaves[0])) { L.duplicada = true; L.avisos.push("Repetida na planilha — ignorada"); }
      chaves.forEach((k) => vistas.add(k));
    }
    linhas.push(L);
  }
  return { linhas, erroGeral: linhas.length ? null : "Nenhuma linha preenchida foi encontrada (a linha de exemplo é ignorada)." };
}

function ModalImportarModelo({ t, db, onClose, onImportar, onDesfazer }) {
  const [etapa, setEtapa] = useState(1); // 1 arquivo | 2 prévia | 3 resultado
  const [nomeArquivo, setNomeArquivo] = useState("");
  const [analise, setAnalise] = useState(null);
  const [filtro, setFiltro] = useState("todas");
  const [erro, setErro] = useState("");
  const [resultado, setResultado] = useState(null);
  const [desfeita, setDesfeita] = useState(false);

  const lerArquivo = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErro("");
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" }); // datas chegam como número (serial do Excel)
      const nomeAba = wb.SheetNames.find((n) => semAcento(n) === "LANCAMENTOS") || wb.SheetNames[0];
      const matriz = XLSX.utils.sheet_to_json(wb.Sheets[nomeAba], { header: 1, defval: "", raw: true });
      const a = analisarPlanilhaModelo(db, matriz);
      if (a.erroGeral) { setErro(a.erroGeral); return; }
      setAnalise(a); setNomeArquivo(file.name);
      setFiltro(a.linhas.some((l) => l.erros.length) ? "erro" : "todas");
      setEtapa(2);
    } catch (err) {
      console.error(err);
      setErro("Não foi possível ler esse arquivo. Confirme que é um .xlsx válido.");
    }
  };

  const linhas = analise?.linhas || [];
  const comErro = linhas.filter((l) => l.erros.length);
  const duplicadas = linhas.filter((l) => !l.erros.length && l.duplicada);
  const validas = linhas.filter((l) => !l.erros.length && !l.duplicada);
  const totalLanc = validas.reduce((s, l) => s + l.qtdLancamentos, 0);
  const totalValor = validas.reduce((s, l) => s + l.totalGerado * (l.tipo === "Despesa" ? 1 : 0), 0);
  const totalReceita = validas.reduce((s, l) => s + l.totalGerado * (l.tipo === "Receita" ? 1 : 0), 0);
  const visiveis = filtro === "erro" ? comErro : filtro === "dup" ? duplicadas : filtro === "ok" ? validas : linhas;

  const confirmar = () => {
    const importacaoId = uid();
    const transacoes = validas.flatMap((l) => gerarTransacoesLinhaModelo(l, importacaoId));
    onImportar({ importacaoId, transacoes, nomeArquivo, linhasImportadas: validas.length });
    setResultado({ importacaoId, total: transacoes.length, linhas: validas.length, erros: comErro.length, duplicadas: duplicadas.length });
    setEtapa(3);
  };

  const Chip = ({ id, label, n }) => (
    <button onClick={() => setFiltro(id)} style={{ padding: "5px 11px", borderRadius: 8, border: `1px solid ${filtro === id ? t.primary : t.border}`, background: filtro === id ? `${t.primary}18` : "transparent", color: filtro === id ? t.primary : t.text, fontWeight: 600, fontSize: 12 }}>{label} ({n})</button>
  );

  return (
    <ModalShell t={t} title="Importar planilha modelo" onClose={onClose} maxWidth={etapa === 2 ? 860 : 460}>
      {etapa === 1 && (
        <>
          <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 14, lineHeight: 1.55 }}>
            Envie a <strong>planilha modelo</strong> preenchida (aba "Lançamentos"). Cada linha pode ser uma despesa ou receita <strong>à vista, parcelada ou fixa</strong>, com conta ou cartão, categoria e subcategoria. Antes de importar você vê uma prévia com o que está certo e o que precisa de ajuste.
          </p>
          <label style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 8, border: `1.5px dashed ${t.border}`, borderRadius: 12, padding: "28px 16px", cursor: "pointer", color: t.textMuted }}>
            <Upload size={22} />
            <span style={{ fontSize: 12.5 }}>Clique para escolher o arquivo .xlsx</span>
            <input type="file" accept=".xlsx" onChange={lerArquivo} style={{ display: "none" }} />
          </label>
          {erro && <div style={{ color: t.danger, fontSize: 12, marginTop: 10, lineHeight: 1.5 }}>{erro}</div>}
        </>
      )}

      {etapa === 2 && (
        <>
          <p style={{ fontSize: 12, color: t.textMuted, marginBottom: 10 }}>{nomeArquivo} — {linhas.length} linha(s) lidas.</p>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 10, marginBottom: 12 }}>
            <div style={{ border: `1px solid ${t.border}`, borderTop: "3px solid #1BAF7A", borderRadius: 12, padding: "10px 12px" }}><div style={{ fontSize: 11.5, color: t.textMuted }}>Prontas para importar</div><div className="mono" style={{ fontSize: 18, fontWeight: 700 }}>{validas.length} <span style={{ fontSize: 12, color: t.textMuted, fontWeight: 500 }}>linha(s)</span></div><div style={{ fontSize: 11.5, color: t.textMuted }}>geram {totalLanc} lançamento(s)</div></div>
            <div style={{ border: `1px solid ${t.border}`, borderTop: `3px solid ${t.danger}`, borderRadius: 12, padding: "10px 12px" }}><div style={{ fontSize: 11.5, color: t.textMuted }}>Despesas / receitas</div><div className="mono" style={{ fontSize: 14, fontWeight: 700, color: t.danger }}>− {fmtBRL(totalValor)}</div><div className="mono" style={{ fontSize: 14, fontWeight: 700, color: t.primary }}>+ {fmtBRL(totalReceita)}</div></div>
            <div style={{ border: `1px solid ${t.border}`, borderTop: `3px solid ${comErro.length ? t.danger : t.border}`, borderRadius: 12, padding: "10px 12px" }}><div style={{ fontSize: 11.5, color: t.textMuted }}>Com erro (não importadas)</div><div className="mono" style={{ fontSize: 18, fontWeight: 700, color: comErro.length ? t.danger : t.text }}>{comErro.length}</div><div style={{ fontSize: 11.5, color: t.textMuted }}>{duplicadas.length} já existem (ignoradas)</div></div>
          </div>

          <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 8 }}>
            <Chip id="todas" label="Todas" n={linhas.length} />
            <Chip id="erro" label="Com erro" n={comErro.length} />
            <Chip id="dup" label="Já existem" n={duplicadas.length} />
            <Chip id="ok" label="Prontas" n={validas.length} />
          </div>

          <div style={{ maxHeight: 330, overflow: "auto", border: `1px solid ${t.border}`, borderRadius: 10 }} className="scrollbar">
            <table style={{ width: "100%", minWidth: 760, borderCollapse: "collapse", fontSize: 12 }}>
              <thead style={{ position: "sticky", top: 0, background: t.surface }}>
                <tr style={{ textAlign: "left", color: t.textMuted }}>
                  {["Linha", "Tipo", "Descrição", "Valor", "Data", "Lançamento", "Origem / categoria", "Resultado"].map((h) => <th key={h} style={{ padding: "8px 10px", fontWeight: 600, fontSize: 11, borderBottom: `1px solid ${t.border}` }}>{h}</th>)}
                </tr>
              </thead>
              <tbody>
                {visiveis.length === 0 && <tr><td colSpan={8} style={{ padding: 16, textAlign: "center", color: t.textMuted }}>Nenhuma linha neste filtro.</td></tr>}
                {visiveis.map((l) => {
                  const erroL = l.erros.length > 0;
                  return (
                    <tr key={l.linha} style={{ background: erroL ? `${t.danger}0D` : "transparent" }}>
                      <td className="mono" style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}`, color: t.textMuted }}>{l.linha}</td>
                      <td style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}` }}>{l.tipo || "—"}</td>
                      <td style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}`, maxWidth: 190, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{l.descricao || "—"}</td>
                      <td className="mono" style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}`, textAlign: "right", whiteSpace: "nowrap" }}>{l.valor > 0 ? fmtBRL(l.valor + (l.multa || 0)) : "—"}</td>
                      <td className="mono" style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}`, whiteSpace: "nowrap" }}>{l.data ? dataBR(l.data) : "—"}</td>
                      <td style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}`, whiteSpace: "nowrap" }}>{l.modo === "vista" ? "À vista" : l.modo === "parcelada" ? `${l.qtd || "?"}x parcelas` : l.modo === "fixa" ? `Fixa ${l.qtd}x` : "—"}</td>
                      <td style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}`, maxWidth: 170, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{[l.origemNome, l.categoriaNome].filter(Boolean).join(" · ") || "—"}</td>
                      <td style={{ padding: "7px 10px", borderBottom: `1px solid ${t.border}`, minWidth: 210 }}>
                        {erroL ? l.erros.map((m, k) => <div key={k} style={{ color: t.danger, fontSize: 11.5 }}>✗ {m}</div>)
                          : l.duplicada ? <span style={{ color: t.textMuted, fontSize: 11.5 }}>{l.avisos[l.avisos.length - 1]}</span>
                          : <span style={{ color: "#1BAF7A", fontWeight: 600, fontSize: 11.5 }}>✓ Gera {l.qtdLancamentos} lançamento(s)</span>}
                        {!erroL && !l.duplicada && l.avisos.map((m, k) => <div key={k} style={{ color: t.accent, fontSize: 11 }}>⚠ {m}</div>)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          {comErro.length > 0 && <p style={{ fontSize: 11.5, color: t.textMuted, margin: "8px 0 0", lineHeight: 1.5 }}>Linhas com erro não são importadas. Corrija na planilha e importe de novo: o que já foi importado não duplica.</p>}

          <div style={{ display: "flex", gap: 8, marginTop: 14 }}>
            <button onClick={() => { setEtapa(1); setAnalise(null); }} style={{ ...btnGhost(t), flex: 1, justifyContent: "center" }}>Escolher outro arquivo</button>
            <button disabled={validas.length === 0} onClick={confirmar} style={{ ...btnPrimary(t), flex: 2, justifyContent: "center", opacity: validas.length ? 1 : 0.5 }}>
              <Upload size={15} /> Importar {totalLanc} lançamento(s) ({validas.length} linha{validas.length === 1 ? "" : "s"})
            </button>
          </div>
        </>
      )}

      {etapa === 3 && resultado && (
        <div style={{ textAlign: "center", padding: "10px 0" }}>
          <PartyPopper size={30} color={desfeita ? t.textMuted : t.primary} style={{ marginBottom: 10 }} />
          {desfeita ? (
            <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 14 }}>Importação desfeita. Os {resultado.total} lançamento(s) foram removidos.</div>
          ) : (<>
            <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 6 }}>{resultado.total} lançamento(s) importado(s)!</div>
            <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 16, lineHeight: 1.6 }}>
              {resultado.linhas} linha(s) da planilha
              {resultado.duplicadas > 0 ? ` · ${resultado.duplicadas} já existiam (ignoradas)` : ""}
              {resultado.erros > 0 ? ` · ${resultado.erros} com erro (não importadas)` : ""}
            </div>
            <button onClick={() => { onDesfazer(resultado.importacaoId); setDesfeita(true); }} style={{ ...btnGhost(t), width: "100%", justifyContent: "center", marginBottom: 8, color: t.danger }}><Trash2 size={14} /> Desfazer importação</button>
          </>)}
          <button onClick={onClose} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center" }}>Concluir</button>
        </div>
      )}
    </ModalShell>
  );
}

/* ============================================================
   IMPORTAÇÃO DE FATURA DE CARTÃO (CSV/Excel do banco) — vira despesa no cartão escolhido
   Nubank: date,title,amount (valor negativo = pagamento/estorno/crédito). Outros bancos: leitor genérico.
   ============================================================ */
function lerCSVTexto(texto) {
  const t = String(texto || "").replace(/^﻿/, "");
  const primeira = t.split(/\r?\n/)[0] || "";
  const sep = (primeira.match(/;/g) || []).length > (primeira.match(/,/g) || []).length ? ";" : ",";
  const linhas = []; let campo = "", linha = [], aspas = false;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (aspas) {
      if (c === '"') { if (t[i + 1] === '"') { campo += '"'; i++; } else aspas = false; }
      else campo += c;
    } else if (c === '"') aspas = true;
    else if (c === sep) { linha.push(campo); campo = ""; }
    else if (c === "\n" || c === "\r") { if (c === "\r" && t[i + 1] === "\n") i++; linha.push(campo); campo = ""; if (linha.some((x) => x !== "")) linhas.push(linha); linha = []; }
    else campo += c;
  }
  linha.push(campo); if (linha.some((x) => x !== "")) linhas.push(linha);
  return linhas;
}

/* ---------- Fatura em PDF (ex.: Mercado Pago) ---------- */
const PDFJS_VERSAO = "4.10.38";
async function carregarPdfJs() {
  if (window.pdfjsLib) return window.pdfjsLib;
  const base = window.__PDFJS_BASE || `https://cdn.jsdelivr.net/npm/pdfjs-dist@${PDFJS_VERSAO}/build`;
  const lib = await import(/* @vite-ignore */ `${base}/pdf.min.mjs`);
  // o worker precisa ser local à página: baixa o script e cria um blob
  const codigo = await (await fetch(`${base}/pdf.worker.min.mjs`)).text();
  lib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([codigo], { type: "text/javascript" }));
  window.pdfjsLib = lib;
  return lib;
}

async function linhasDoPdf(file) {
  const pdfjs = await carregarPdfJs();
  const doc = await pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
  const linhas = [];
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n);
    const tc = await page.getTextContent();
    const porY = new Map();
    tc.items.forEach((it) => {
      if (!it.str || !it.str.trim()) return;
      const y = Math.round(it.transform[5] / 3);
      if (!porY.has(y)) porY.set(y, []);
      porY.get(y).push({ x: it.transform[4], w: it.width, str: it.str });
    });
    [...porY.entries()].sort((a, b) => b[0] - a[0]).forEach(([, arr]) => {
      arr.sort((a, b) => a.x - b.x);
      let txt = "", fim = null;
      arr.forEach((it) => { txt += (fim !== null && it.x - fim > 1.5 ? " " : "") + it.str; fim = it.x + it.w; });
      linhas.push(txt.replace(/\s+/g, " ").trim());
    });
  }
  return linhas;
}

/* Linhas de texto da fatura -> itens { linha, data, titulo, valor } (valor positivo = compra) */
function interpretarFaturaPdf(linhas) {
  const texto = linhas.join("\n");
  // Nomad (Afinz): "Extrato Referente ao mês de ..." e lançamentos "DD/MM/AAAA DESCRIÇÃO(NN/NN) R$ valor"
  if (/nomad/i.test(texto) && /Extrato Referente/i.test(texto)) {
    const itensN = [];
    let dentroN = false;
    linhas.forEach((ln, idx) => {
      if (/Extrato Referente/i.test(ln)) { dentroN = true; return; }
      if (!dentroN) return;
      const m = ln.match(/^(\d{2})\/(\d{2})\/(\d{4})\s+(.+?)\s+(-\s*)?R\$\s*([\d.]+,\d{2})$/);
      if (!m) return;
      let desc = m[4].trim();
      let valor = parseValorCelula(m[6]);
      if (m[5]) valor = -valor;
      let data = `${m[3]}-${m[2]}-${m[1]}`;
      const pm = desc.match(/\s*\((\d{1,2})\/(\d{1,2})\)\s*$/);
      if (pm) {
        desc = `${desc.replace(/\s*\(\d{1,2}\/\d{1,2}\)\s*$/, "").trim()} - Parcela ${Number(pm[1])}/${Number(pm[2])}`;
        data = addMonthsISO(data, Number(pm[1]) - 1); // a data do PDF é a da compra original
      }
      if (!valor) return;
      itensN.push({ linha: idx + 1, data, titulo: desc, valor });
    });
    return { banco: "Nomad (PDF)", nubank: false, pdf: true, itens: itensN };
  }
  const mercadoPago = /mercado\s*pago/i.test(texto);
  const mFech = texto.match(/Fechamento da fatura\s+(\d{2})\/(\d{2})\/(\d{4})/i) || texto.match(/Emitida em:\s*(\d{2})\/(\d{2})\/(\d{4})/i);
  if (!mFech) return { erro: "Não encontrei a data de fechamento da fatura no PDF." };
  const anoFech = Number(mFech[3]), mesFech = Number(mFech[2]);
  const itens = [];
  let dentro = false;
  linhas.forEach((ln, idx) => {
    if (/^Cart[aã]o\b.*\[/i.test(ln)) { dentro = true; return; }
    if (!dentro) return;
    if (/^Total\b/i.test(ln)) { dentro = false; return; }
    const m = ln.match(/^(\d{2})\/(\d{2})\s+(.+?)\s+(-\s*)?R\$\s*([\d.]+,\d{2})$/);
    if (!m) return;
    const dia = Number(m[1]), mes = Number(m[2]);
    let desc = m[3].trim();
    let valor = parseValorCelula(m[5]);
    if (m[4]) valor = -valor;
    const ano = mes > mesFech ? anoFech - 1 : anoFech;
    let data = `${ano}-${String(mes).padStart(2, "0")}-${String(dia).padStart(2, "0")}`;
    const pm = desc.match(/\s*Parcela\s+(\d+)\s+de\s+(\d+)\s*$/i);
    if (pm) {
      desc = `${desc.replace(/\s*Parcela\s+\d+\s+de\s+\d+\s*$/i, "").trim()} - Parcela ${pm[1]}/${pm[2]}`;
      // a data do PDF é a da compra original; a parcela do mês cai (n-1) meses depois
      data = addMonthsISO(data, Number(pm[1]) - 1);
    }
    if (!valor) return;
    itens.push({ linha: idx + 1, data, titulo: desc, valor });
  });
  return { banco: mercadoPago ? "Mercado Pago (PDF)" : "PDF da fatura", nubank: false, pdf: true, itens };
}

/* Despesas geradas por uma meta (tx.metaId): ao dar baixa, o valor pago vira aporte na caixinha da meta (movimento com txId).
   Se o valor for editado, o aporte acompanha; se a baixa for desfeita, a despesa cancelada ou excluída, o aporte sai. */
/* Aportes/retiradas da caixinha que NÃO vieram do pagamento das despesas da meta (lançados à mão antes ou depois). */
const saldoExternoMeta = (meta) => fluxoMetaMov((meta.movimentos || []).filter((mv) => !mv.txId));
function reajustarDespesasMeta(db, forcarMetaId) {
  if (!db || !Array.isArray(db.metas) || !db.metas.length) return db;
  const txs = db.transacoes || [];
  const grupos = new Map();
  txs.forEach((x) => { if (x.metaId && x.grupoParcelamento) { const k = x.metaId + "|" + x.grupoParcelamento; if (!grupos.has(k)) grupos.set(k, []); grupos.get(k).push(x); } });
  const novos = new Map();
  grupos.forEach((lista, k) => {
    const meta = db.metas.find((m) => m.id === lista[0].metaId);
    if (!meta) return;
    const pagas = lista.filter((x) => x.status === "concluido");
    if (!(forcarMetaId && meta.id === forcarMetaId) && !pagas.some((x) => x.metaAjuste !== x.valor)) return;
    const pend = lista.filter((x) => x.status === "pendente").sort((a, b) => (a.data || "").localeCompare(b.data || ""));
    pagas.forEach((x) => novos.set(x.id, { ...x, metaAjuste: x.valor }));
    if (!pend.length) return;
    const restanteC = Math.round(((Number(meta.valorAlvo) || 0) - saldoExternoMeta(meta) - pagas.reduce((s, x) => s + (Number(x.valor) || 0), 0)) * 100);
    if (restanteC <= 0) return;
    const base = Math.floor(restanteC / pend.length);
    pend.forEach((x, i) => {
      const c = i === pend.length - 1 ? restanteC - base * (pend.length - 1) : base;
      novos.set(x.id, { ...x, valor: c / 100 });
    });
  });
  if (!novos.size) return db;
  return { ...db, transacoes: txs.map((x) => novos.get(x.id) || x) };
}

function sincronizarAportesMeta(db, forcarMetaId) {
  db = reajustarDespesasMeta(db, forcarMetaId);
  if (!db || !Array.isArray(db.metas) || !db.metas.length) return db;
  const txs = db.transacoes || [];
  const porId = new Map(txs.map((x) => [x.id, x]));
  const alvo = new Map();
  txs.forEach((x) => { if (x.metaId && x.status === "concluido") alvo.set(x.id, x); });
  let mudou = false;
  const metas = db.metas.map((m) => {
    let movs = m.movimentos || [];
    const jaTem = new Set();
    let alterou = false;
    const novos = [];
    movs.forEach((mv) => {
      if (!mv.txId) { novos.push(mv); return; }
      const x = alvo.get(mv.txId);
      if (!x || x.metaId !== m.id) { alterou = true; return; }
      jaTem.add(mv.txId);
      const valor = Number(x.valor) || 0;
      const data = x.dataBaixa || x.data;
      if (mv.valor !== valor || mv.data !== data) { alterou = true; novos.push({ ...mv, valor, data }); } else novos.push(mv);
    });
    alvo.forEach((x) => {
      if (x.metaId !== m.id || jaTem.has(x.id)) return;
      alterou = true;
      novos.unshift({ id: uid(), tipo: "aporte", valor: Number(x.valor) || 0, data: x.dataBaixa || x.data, criadoEm: nowISO(), txId: x.id, obs: "Pagamento da despesa da meta" });
    });
    if (!alterou) return m;
    mudou = true;
    return { ...m, movimentos: novos };
  });
  void porId;
  return mudou ? { ...db, metas } : db;
}

const baseDescricaoTx = (d) => String(d || "").replace(/\s*\(\d+\/\d+\)\s*$/, "");
const RX_PARCELA_FATURA = /\s*-?\s*parcela\s+(\d+)\s*\/\s*(\d+)\s*$/i;

/* Matriz (linha 1 = cabeçalho) → [{ data, titulo, valor (com sinal do banco) }] */
function interpretarFatura(matriz) {
  if (!matriz || matriz.length < 2) return { erro: "O arquivo está vazio." };
  const cab = matriz[0].map(semAcento);
  const achar = (nomes) => cab.findIndex((h) => nomes.some((n) => h === n || h.includes(n)));
  const iData = achar(["DATE", "DATA"]);
  const iTitulo = achar(["TITLE", "DESCRI", "ESTABELECIMENTO", "HISTORICO", "LANCAMENTO"]);
  const iValor = achar(["AMOUNT", "VALOR"]);
  if (iData < 0 || iTitulo < 0 || iValor < 0) return { erro: "Não reconheci as colunas (preciso de data, descrição e valor no cabeçalho)." };
  const nubank = cab.length === 3 && cab[0] === "DATE" && cab[1] === "TITLE" && cab[2] === "AMOUNT";
  const itens = [];
  for (let i = 1; i < matriz.length; i++) {
    const r = matriz[i];
    const data = dataImportISO(r[iData]);
    const titulo = String(r[iTitulo] ?? "").trim();
    const valor = parseValorCelula(typeof r[iValor] === "string" ? r[iValor].replace(/\s+/g, "") : r[iValor]);
    if (!data || !titulo || !valor) continue;
    itens.push({ linha: i + 1, data, titulo, valor });
  }
  return { banco: nubank ? "Nubank" : "Formato genérico", nubank, itens };
}

function ModalImportarFatura({ t, db, onClose, onImportar, onDesfazer }) {
  const [etapa, setEtapa] = useState(1);
  const [cartaoId, setCartaoId] = useState("");
  const [nomeArquivo, setNomeArquivo] = useState("");
  const [leitura, setLeitura] = useState(null);
  const [erro, setErro] = useState("");
  const [catPadrao, setCatPadrao] = useState(""); // "catId|subId"
  const [catLinha, setCatLinha] = useState({});   // linha -> "catId|subId"
  const [mesFatura, setMesFatura] = useState(""); // "" = automático (datas como vieram); "AAAA-MM" = mês de fechamento escolhido
  const [modoData, setModoData] = useState("vencimento"); // data gravada nos lançamentos: vencimento (padrão) | fechamento | compra
  const [descEdit, setDescEdit] = useState({});   // linha -> descrição editada à mão
  const [desmarcadas, setDesmarcadas] = useState(() => new Set());
  const [marcadasExtra, setMarcadasExtra] = useState(() => new Set()); // créditos que a pessoa decidiu tratar
  const [futuras, setFuturas] = useState(true);
  const [antecNao, setAntecNao] = useState(() => new Set()); // antecipações que a pessoa NÃO quer manter
  const [inverterSinal, setInverterSinal] = useState(false);
  const [bancoManual, setBancoManual] = useState(""); // "" = o que o sistema detectou
  const [resultado, setResultado] = useState(null);
  const [desfeita, setDesfeita] = useState(false);

  const cartoes = (db.cartoes || []).filter((c) => c.status === "ativo");
  const cats = ordenarPorNome((db.categorias || []).filter((c) => c.tipo === "Despesa" && c.status === "ativo" && !ehCategoriaSistema(c)));
  const opcoesCat = cats.flatMap((c) => [
    { v: `${c.id}|`, label: c.nome },
    ...ordenarPorNome((db.subcategorias || []).filter((s) => s.categoriaId === c.id && s.status === "ativo")).map((s) => ({ v: `${c.id}|${s.id}`, label: `${c.nome} › ${s.nome}` }))
  ]);
  const rotuloCat = (v) => (opcoesCat.find((o) => o.v === v) || {}).label || "";

  const cartaoSel = (db.cartoes || []).find((c) => c.id === cartaoId);
  const diaFech = Number(cartaoSel?.diaFechamento) || 0;
  const diaVenc = Number(cartaoSel?.diaVencimento) || 0;
  const mesFechamentoDe = (iso) => { const [y, m, d] = iso.split("-").map(Number); const base = d <= diaFech ? new Date(y, m - 1, 1) : new Date(y, m, 1); return `${base.getFullYear()}-${String(base.getMonth() + 1).padStart(2, "0")}`; };
  const mesAuto = useMemo(() => {
    if (!leitura || !diaFech) return "";
    const maior = leitura.itens.filter((it) => it.valor > 0).reduce((mx, it) => (it.data > mx ? it.data : mx), "");
    return maior ? mesFechamentoDe(maior) : "";
  }, [leitura, diaFech]);
  const mesEf = mesFatura || mesAuto;
  const cicloEf = useMemo(() => {
    if (!diaFech || !mesEf) return null;
    const [a, m] = mesEf.split("-").map(Number);
    const c = cicloFaturaMes({ diaFechamento: diaFech }, a, m - 1);
    const dia1 = (iso) => { const [y, mm, d] = iso.split("-").map(Number); const dt = new Date(y, mm - 1, d + 1); return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(dt.getDate()).padStart(2, "0")}`; };
    let venc = "";
    if (diaVenc) { const dt = diaVenc > diaFech ? new Date(a, m - 1, diaVenc) : new Date(a, m, diaVenc); venc = `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(dt.getDate()).padStart(2, "0")}`; }
    return { inicio: c.inicio, fim: c.fim, primeiroDia: dia1(c.inicio), venc };
  }, [diaFech, diaVenc, mesEf]);

  const lerArquivo = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErro("");
    try {
      let matriz;
      if (/\.pdf$/i.test(file.name) || file.type === "application/pdf") {
        const lp = interpretarFaturaPdf(await linhasDoPdf(file));
        if (lp.erro) { setErro(lp.erro); return; }
        if (lp.itens.length === 0) { setErro("Não encontrei compras nesse PDF. Ele precisa ser a fatura original (com texto, não uma foto)."); return; }
        setLeitura(lp); setBancoManual(""); setNomeArquivo(file.name); setMesFatura(""); setModoData("vencimento"); setDescEdit({}); setCatLinha({}); setDesmarcadas(new Set()); setMarcadasExtra(new Set()); setEtapa(2);
        return;
      }
      if (/\.csv$/i.test(file.name) || file.type === "text/csv") matriz = lerCSVTexto(await file.text());
      else {
        const wb = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true });
        matriz = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "", raw: true });
      }
      const l = interpretarFatura(matriz);
      if (l.erro) { setErro(l.erro); return; }
      if (l.itens.length === 0) { setErro("Não encontrei nenhuma linha com data, descrição e valor."); return; }
      setLeitura(l); setBancoManual(""); setNomeArquivo(file.name); setMesFatura(""); setModoData("vencimento"); setDescEdit({}); setCatLinha({}); setDesmarcadas(new Set()); setMarcadasExtra(new Set());
      setEtapa(2);
    } catch (err) {
      console.error(err);
      setErro("Não foi possível ler esse arquivo. Use o CSV ou Excel exportado pelo banco.");
    }
  };

  // Histórico: descrição já usada antes -> mesma categoria/subcategoria
  const memoria = useMemo(() => {
    const porNome = new Map(); const porInicio = new Map();
    [...(db.transacoes || [])].filter((x) => x.tipo === "Despesa" && x.categoriaId && x.status !== "cancelado").sort((a, b) => (a.data || "").localeCompare(b.data || "")).forEach((x) => {
      const base = semAcento(baseDescricaoTx(x.descricao));
      const val = `${x.categoriaId}|${x.subcategoriaId || ""}`;
      porNome.set(base, val);
      const ini = base.split(" ").slice(0, 2).join(" ");
      if (ini.includes(" ")) porInicio.set(ini, val);
    });
    return { porNome, porInicio };
  }, [db.transacoes]);

  const existentes = useMemo(() => {
    const exatas = new Map(); const parcelas = new Map(); const catDeChave = new Map(); const parecidas = []; const lista = [];
    const empilha = (m, k, id) => { if (!m.has(k)) m.set(k, []); m.get(k).push(id); };
    const tokens = (d) => semAcento(baseDescricaoTx(d)).split(/[^A-Z0-9]+/).filter((w) => w.length >= 4 && !/^\d+$/.test(w));
    (db.transacoes || []).filter((x) => x.status !== "cancelado").forEach((x) => {
      if (x.tipo === "Despesa" && !(x.origemTipo === "conta" && x.grupoPagamentoFatura)) parecidas.push({ cents: Math.round((Number(x.valor) || 0) * 100), data: x.data, tk: tokens(x.descricao), origemId: x.origemId, origemTipo: x.origemTipo, parcelado: x.parcelaTotal > 1 });
      if (x.origemTipo !== "cartao") return;
      const cat = x.categoriaId ? `${x.categoriaId}|${x.subcategoriaId || ""}` : "";
      empilha(exatas, chaveDuplicidadeTx(x), x.id); if (cat) catDeChave.set(chaveDuplicidadeTx(x), cat);
      lista.push({ id: x.id, cents: Math.round((Number(x.valor) || 0) * 100), pa: x.parcelaAtual || 1, pt: x.parcelaTotal || 1, tk: tokens(x.descricao), data: x.data, origemId: x.origemId, status: x.status, cat });
      if (x.parcelaTotal > 1) { const k = `${x.origemId}|${Math.round((Number(x.valor) || 0) * 100)}|${x.parcelaAtual}|${x.parcelaTotal}`; empilha(parcelas, k, x.id); if (cat) catDeChave.set(k, cat); }
    });
    return { exatas, parcelas, catDeChave, parecidas, tokens, lista };
  }, [db.transacoes]);

  const linhas = useMemo(() => {
    if (!leitura) return [];
    const vistas = new Set();
    const consumidos = new Set();
    const livre = (m, k) => (m.get(k) || []).find((id) => !consumidos.has(id));
    const out = leitura.itens.map((it) => {
      const v = inverterSinal ? -it.valor : it.valor;
      const pm = it.titulo.match(RX_PARCELA_FATURA);
      const nomeBase = (pm ? it.titulo.replace(RX_PARCELA_FATURA, "") : it.titulo).trim();
      const parcelaAtual = pm ? Number(pm[1]) : 1, parcelaTotal = pm ? Number(pm[2]) : 1;
      const tituloN = semAcento(it.titulo);
      let tipoLinha = "compra";
      if (v < 0) tipoLinha = /^PAGAMENTO/.test(tituloN) ? "pagamento" : "credito";
      const L = { ...it, valorAbs: Math.abs(v), tipoLinha, dataEf: it.data, nome: aplicaCaixa(descEdit[it.linha] !== undefined && String(descEdit[it.linha]).trim() ? String(descEdit[it.linha]).trim() : nomeBase), parcelaAtual, parcelaTotal };
      if (tipoLinha === "compra" && cicloEf && modoData === "fechamento") L.dataEf = cicloEf.fim;
      else if (tipoLinha === "compra" && cicloEf && modoData === "vencimento") L.dataEf = cicloEf.venc || cicloEf.fim;
      else if (tipoLinha === "compra" && mesFatura && cicloEf) {
        // mês de fatura escolhido à mão: compras fora do ciclo são encaixadas nele (primeiro/último dia do ciclo)
        if (L.data > cicloEf.fim) L.dataEf = cicloEf.fim;
        else if (L.data <= cicloEf.inicio) L.dataEf = cicloEf.primeiroDia;
      }
      if (tipoLinha === "compra") {
        const base = semAcento(nomeBase);
        L.sugestao = memoria.porNome.get(base) || memoria.porInicio.get(base.split(" ").slice(0, 2).join(" ")) || "";
        const descFinal = parcelaTotal > 1 ? `${L.nome} (${parcelaAtual}/${parcelaTotal})` : L.nome;
        const chave = chaveDuplicidadeTx({ tipo: "Despesa", descricao: descFinal, valor: L.valorAbs, data: it.data, origemId: cartaoId });
        const chaveP = parcelaTotal > 1 ? `${cartaoId}|${Math.round(L.valorAbs * 100)}|${parcelaAtual}|${parcelaTotal}` : null;
        const idPa = cartaoId && chaveP ? livre(existentes.parcelas, chaveP) : null;
        const idEx = cartaoId ? livre(existentes.exatas, chave) : null;
        if (idPa || idEx) { consumidos.add(idPa || idEx); L.duplicada = "Já existe nesse cartão"; L.catExistente = existentes.catDeChave.get(idPa ? chaveP : chave) || ""; }
        else if (parcelaTotal <= 1 && existentes.parecidas.some((x) => {
          // à vista com mesmo valor, nome parecido (palavra em comum) e data próxima, em qualquer conta/cartão
          if (x.cents !== Math.round(L.valorAbs * 100) || x.parcelado || !x.data) return false;
          const dias = Math.abs((new Date(`${x.data}T12:00:00`) - new Date(`${it.data}T12:00:00`)) / 86400000);
          if (dias > 10) return false;
          const meus = existentes.tokens(nomeBase);
          return meus.some((w) => x.tk.some((o) => o === w || o.includes(w) || w.includes(o)));
        })) L.duplicada = "Parece já existir (valor e nome parecidos)";
        else if (vistas.has(chave)) L.duplicada = "Repetida no arquivo — confira";
        vistas.add(chave);
      }
      return L;
    });
    // Conferência mais solta (1 centavo de diferença, nome diferente, numeração de parcela diferente) — um cadastro só casa com uma linha
    if (cartaoId && out.length) {
      const datas = out.filter((L) => L.tipoLinha === "compra").map((L) => L.data).sort();
      const dia = (iso, n) => { const d = new Date(`${iso}T12:00:00`); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); };
      const ini = datas.length ? dia(datas[0], -20) : "", fim = datas.length ? dia(datas[datas.length - 1], 45) : "";
      const cand = existentes.lista.filter((x) => x.origemId === cartaoId && x.status !== "concluido" && x.data && x.data >= ini && x.data <= fim);
      const proximo = (L, x) => Math.abs(x.cents - Math.round(L.valorAbs * 100)) <= 2;
      const nomeParecido = (L, x) => { const meus = existentes.tokens(L.titulo.replace(RX_PARCELA_FATURA, "")); return meus.some((w) => x.tk.some((o) => o === w || o.includes(w) || w.includes(o))); };
      const livres = () => cand.filter((x) => !consumidos.has(x.id));
      const marca = (L, x, texto) => { consumidos.add(x.id); L.duplicada = texto; L.catExistente = x.cat || ""; };
      const abertas = () => out.filter((L) => L.tipoLinha === "compra" && !L.duplicada);
      // 1) mesma parcela (n/N) e valor com até 2 centavos de diferença
      abertas().forEach((L) => { if (L.parcelaTotal <= 1) return; const x = livres().find((y) => proximo(L, y) && y.pa === L.parcelaAtual && y.pt === L.parcelaTotal); if (x) marca(L, x, "Já existe nesse cartão"); });
      // 2) mesmo valor + nome parecido
      abertas().forEach((L) => { const x = livres().find((y) => proximo(L, y) && nomeParecido(L, y)); if (x) marca(L, x, "Parece já existir (valor e nome parecidos)"); });
      // 3) mesmo valor, mesmo tipo (à vista ou parcelada), mesma fatura — nome diferente
      abertas().forEach((L) => { const x = livres().find((y) => proximo(L, y) && (L.parcelaTotal > 1) === (y.pt > 1)); if (x) marca(L, x, "Parece já existir (mesmo valor na fatura)"); });
      // 4) IOF de compra internacional: o cadastro costuma somar compra + IOF
      out.forEach((L, i) => {
        if (L.tipoLinha !== "compra" || L.duplicada || !/^IOF\b/.test(semAcento(L.titulo))) return;
        const par = out.find((M, j) => j !== i && M.tipoLinha === "compra" && !M.duplicada && M.data === L.data && !/^IOF\b/.test(semAcento(M.titulo)) && livres().some((y) => Math.abs(y.cents - (Math.round(M.valorAbs * 100) + Math.round(L.valorAbs * 100))) <= 2));
        if (!par) return;
        const x = livres().find((y) => Math.abs(y.cents - (Math.round(par.valorAbs * 100) + Math.round(L.valorAbs * 100))) <= 2);
        consumidos.add(x.id); L.duplicada = par.duplicada = "Parece já existir (compra + IOF)"; L.catExistente = par.catExistente = x.cat || "";
      });
    }
    // Antecipação: a mesma compra aparece na fatura com mais de uma parcela (ex.: 9/10 e 10/10)
    const grp = new Map();
    out.forEach((L) => { if (L.tipoLinha === "compra" && L.parcelaTotal > 1) { const k = `${semAcento(L.nome)}|${L.parcelaTotal}`; if (!grp.has(k)) grp.set(k, []); grp.get(k).push(L); } });
    grp.forEach((arr, k) => { if (new Set(arr.map((x) => x.parcelaAtual)).size > 1) { const min = Math.min(...arr.map((x) => x.parcelaAtual)); arr.forEach((x) => { x.antecKey = k; x.antecMin = min; }); } });
    return out;
  }, [leitura, inverterSinal, cartaoId, memoria, existentes, descEdit, mesFatura, cicloEf, modoData]);

  const ehDupExistente = (L) => L.duplicada === "Já existe nesse cartão" || (L.duplicada || "").startsWith("Parece já existir");
  const marcada = (L) => L.tipoLinha === "compra" && !desmarcadas.has(L.linha) && !(L.antecKey && antecNao.has(L.antecKey) && L.parcelaAtual > L.antecMin) && !(ehDupExistente(L) && !marcadasExtra.has(L.linha));
  const catDe = (L) => catLinha[L.linha] ?? (L.sugestao || L.catExistente || catPadrao);
  const selecionadas = linhas.filter(marcada);
  // parcela da fatura já cadastrada: não reimporta, mas as parcelas futuras que faltam continuam sendo criadas
  const soFuturas = linhas.filter((L) => L.tipoLinha === "compra" && L.parcelaTotal > 1 && L.duplicada === "Já existe nesse cartão" && !marcada(L) && !desmarcadas.has(L.linha) && !marcadasExtra.has(L.linha));
  const chavesNoArquivo = new Set(linhas.filter((L) => L.tipoLinha === "compra" && L.parcelaTotal > 1).map((L) => `${cartaoId}|${Math.round(L.valorAbs * 100)}|${L.parcelaAtual}|${L.parcelaTotal}`));
  const jaTem = (L, p) => [-2, -1, 0, 1, 2].some((d) => { const k = `${cartaoId}|${Math.round(L.valorAbs * 100) + d}|${p}|${L.parcelaTotal}`; return existentes.parcelas.has(k) || chavesNoArquivo.has(k); });
  const faltamFuturas = (L) => { let n = 0; for (let p = L.parcelaAtual + 1; p <= L.parcelaTotal; p++) if (!jaTem(L, p)) n++; return n; };
  const semCategoria = [...selecionadas, ...(futuras ? soFuturas.filter((L) => faltamFuturas(L) > 0) : [])].filter((L) => !catDe(L));
  const totalSel = selecionadas.reduce((s, L) => s + L.valorAbs, 0);
  const pagamentos = linhas.filter((L) => L.tipoLinha === "pagamento");
  const antecipacoes = [...linhas.filter((L) => L.antecKey).reduce((m, L) => m.set(L.antecKey, [...(m.get(L.antecKey) || []), L]), new Map())];
  const creditos = linhas.filter((L) => L.tipoLinha === "credito");
  const totalCreditos = creditos.reduce((s, L) => s + L.valorAbs, 0);
  const jaExistem = linhas.filter((L) => ehDupExistente(L));
  const nFuturas = futuras ? selecionadas.reduce((s, L) => s + faltamFuturas(L), 0) + soFuturas.reduce((s, L) => s + faltamFuturas(L), 0) : 0;
  const pronto = !!cartaoId && (selecionadas.length > 0 || nFuturas > 0) && semCategoria.length === 0;

  const alternar = (L) => {
    if (ehDupExistente(L)) {
      setMarcadasExtra((p) => { const n = new Set(p); n.has(L.linha) ? n.delete(L.linha) : n.add(L.linha); return n; });
      setDesmarcadas((p) => { const n = new Set(p); n.delete(L.linha); return n; });
    } else setDesmarcadas((p) => { const n = new Set(p); n.has(L.linha) ? n.delete(L.linha) : n.add(L.linha); return n; });
  };

  const montar = (importacaoId) => {
    const grupos = new Map(); // mesma compra parcelada => mesmo grupo (também reaproveita o de importações anteriores)
    const grupoDe = (L) => {
      const k = `${semAcento(L.nome)}|${L.parcelaTotal}`;
      if (!grupos.has(k)) {
        const ex = (db.transacoes || []).find((x) => x.origemId === cartaoId && x.grupoParcelamento && x.parcelaTotal === L.parcelaTotal && semAcento(baseDescricaoTx(x.descricao)) === semAcento(L.nome));
        grupos.set(k, ex ? ex.grupoParcelamento : uid());
      }
      return grupos.get(k);
    };
    const out = [];
    selecionadas.forEach((L) => {
      const [categoriaId, subId] = catDe(L).split("|");
      const base = { tipo: "Despesa", origemTipo: "cartao", origemId: cartaoId, categoriaId, subcategoriaId: subId || null, importacaoId, dataInclusao: null, dataRecebimento: null, status: "pendente", dataBaixa: null, contaPagamentoId: null };
      if (L.parcelaTotal <= 1) { out.push({ id: uid(), ...base, descricao: L.nome, valor: L.valorAbs, data: L.dataEf, parcelaAtual: 1, parcelaTotal: 1, grupoParcelamento: null }); return; }
      const g = grupoDe(L);
      const ate = futuras ? L.parcelaTotal : L.parcelaAtual;
      for (let p = L.parcelaAtual; p <= ate; p++) {
        if (p > L.parcelaAtual && jaTem(L, p)) continue; // parcela futura já cadastrada
        out.push({ id: uid(), ...base, descricao: `${L.nome} (${p}/${L.parcelaTotal})`, valor: L.valorAbs, data: addMonthsISO(L.dataEf, p - L.parcelaAtual), parcelaAtual: p, parcelaTotal: L.parcelaTotal, grupoParcelamento: g });
      }
    });
    if (futuras) soFuturas.forEach((L) => {
      if (!catDe(L)) return;
      const [categoriaId, subId] = catDe(L).split("|");
      const g = grupoDe(L);
      for (let p = L.parcelaAtual + 1; p <= L.parcelaTotal; p++) {
        if (jaTem(L, p)) continue;
        out.push({ id: uid(), tipo: "Despesa", origemTipo: "cartao", origemId: cartaoId, categoriaId, subcategoriaId: subId || null, importacaoId, dataInclusao: null, dataRecebimento: null, status: "pendente", dataBaixa: null, contaPagamentoId: null, descricao: `${L.nome} (${p}/${L.parcelaTotal})`, valor: L.valorAbs, data: addMonthsISO(L.dataEf, p - L.parcelaAtual), parcelaAtual: p, parcelaTotal: L.parcelaTotal, grupoParcelamento: g });
      }
    });
    return out;
  };

  const confirmar = () => {
    const importacaoId = uid();
    const transacoes = montar(importacaoId);
    onImportar({ importacaoId, transacoes, nomeArquivo, linhasImportadas: selecionadas.length, rotulo: `fatura do cartão ${cartoes.find((c) => c.id === cartaoId)?.nome || ""}${bancoManual ? ` (formato ${bancoManual})` : ""}` });
    setResultado({ importacaoId, total: transacoes.length, linhas: selecionadas.length, totalValor: totalSel, creditos: totalCreditos, nCreditos: creditos.length });
    setEtapa(3);
  };

  const th = { padding: "8px 8px", fontWeight: 600, fontSize: 11, borderBottom: `1px solid ${t.border}`, textAlign: "left", color: t.textMuted };
  const td = { padding: "6px 8px", borderBottom: `1px solid ${t.border}` };

  return (
    <ModalShell t={t} title="Importar fatura do cartão" onClose={onClose} maxWidth={etapa === 2 ? 980 : 460}>
      {etapa === 1 && (
        <>
          <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 14, lineHeight: 1.55 }}>
            Envie a fatura do banco (<strong>CSV, Excel ou PDF</strong>). Ela é lida como está, sem ajustar colunas. Reconheço automaticamente o <strong>Nubank</strong> (CSV), o <strong>Mercado Pago</strong> e a <strong>Nomad</strong> (PDF); outros bancos em CSV/Excel com data, descrição e valor também funcionam.
          </p>
          <Field label="Cartão que recebe as despesas" t={t} icon={<CreditCard size={14} />}>
            <select value={cartaoId} onChange={(e) => setCartaoId(e.target.value)} style={selectStyle(t)}>
              <option value="">Selecione…</option>
              {cartoes.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
            </select>
          </Field>
          {cartoes.length === 0 && <p style={{ fontSize: 11.5, color: t.danger, margin: "-6px 0 10px" }}>Cadastre um cartão antes de importar.</p>}
          <label style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 8, border: `1.5px dashed ${t.border}`, borderRadius: 12, padding: "26px 16px", cursor: cartaoId ? "pointer" : "not-allowed", color: t.textMuted, opacity: cartaoId ? 1 : 0.55 }}>
            <Upload size={22} />
            <span style={{ fontSize: 12.5 }}>{cartaoId ? "Clique para escolher o arquivo (.csv, .xlsx, .pdf)" : "Escolha o cartão primeiro"}</span>
            <input type="file" accept=".csv,.xlsx,.xls,.pdf" disabled={!cartaoId} onChange={lerArquivo} style={{ display: "none" }} />
          </label>
          {erro && <div style={{ color: t.danger, fontSize: 12, marginTop: 10, lineHeight: 1.5 }}>{erro}</div>}
        </>
      )}

      {etapa === 2 && (
        <>
          <p style={{ fontSize: 12, color: t.textMuted, marginBottom: 10 }}>Dica: clique na descrição para editar antes de importar. {nomeArquivo} — formato <strong>{bancoManual || leitura.banco}</strong>, {linhas.length} linha(s) lidas · cartão <strong>{cartoes.find((c) => c.id === cartaoId)?.nome}</strong></p>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(170px, 1fr))", gap: 10, marginBottom: 12 }}>
            <div style={{ border: `1px solid ${t.border}`, borderTop: "3px solid #1BAF7A", borderRadius: 12, padding: "10px 12px" }}><div style={{ fontSize: 11.5, color: t.textMuted }}>Despesas a importar</div><div className="mono" style={{ fontSize: 18, fontWeight: 700 }}>{selecionadas.length}</div><div className="mono" style={{ fontSize: 12.5, color: t.danger, fontWeight: 700 }}>− {fmtBRL(totalSel)}</div></div>
            <div style={{ border: `1px solid ${t.border}`, borderTop: `3px solid ${t.accent}`, borderRadius: 12, padding: "10px 12px" }}><div style={{ fontSize: 11.5, color: t.textMuted }}>Créditos / estornos</div><div className="mono" style={{ fontSize: 18, fontWeight: 700 }}>{creditos.length}</div><div className="mono" style={{ fontSize: 12.5, color: "#1BAF7A", fontWeight: 700 }}>+ {fmtBRL(totalCreditos)}</div></div>
            <div style={{ border: `1px solid ${t.border}`, borderTop: `3px solid ${t.border}`, borderRadius: 12, padding: "10px 12px" }}><div style={{ fontSize: 11.5, color: t.textMuted }}>Ignoradas</div><div style={{ fontSize: 12, marginTop: 4 }}>{pagamentos.length} pagamento(s) recebido(s)</div><div style={{ fontSize: 12 }}>{jaExistem.length} já existem no sistema</div></div>
          </div>

          <div style={{ border: `1px solid ${t.border}`, borderRadius: 10, padding: "10px 12px", marginBottom: 10, display: "flex", gap: 14, alignItems: "center", flexWrap: "wrap" }}>
            <div style={{ minWidth: 190 }}>
              <div style={{ fontSize: 11.5, fontWeight: 600, color: t.textMuted, marginBottom: 4, display: "flex", alignItems: "center", gap: 5 }}><Calendar size={13} /> Fatura (mês de fechamento)</div>
              {diaFech ? (
                <InputMes value={mesEf} onCommit={(v) => setMesFatura(v)} style={{ ...inputStyle(t), padding: "6px 8px" }} />
              ) : <div style={{ fontSize: 12, color: t.danger }}>Cartão sem dia de fechamento</div>}
            </div>
            <div style={{ flex: 1, minWidth: 240, fontSize: 12, color: t.textMuted, lineHeight: 1.5 }}>
              {cicloEf ? (<>
                As despesas entram na fatura que fecha em <strong>{dataBR(cicloEf.fim)}</strong>{cicloEf.venc ? <> e vence em <strong>{dataBR(cicloEf.venc)}</strong></> : null} (compras de {dataBR(cicloEf.primeiroDia)} a {dataBR(cicloEf.fim)}).
                {mesFatura ? <> {linhas.filter((L) => L.dataEf !== L.data).length} compra(s) com data ajustada. <button onClick={() => { setMesFatura(""); setModoData("vencimento"); }} style={{ background: "none", border: "none", color: t.accent, cursor: "pointer", padding: 0, fontSize: 12, textDecoration: "underline" }}>voltar ao automático</button></> : <> Calculado pelas datas do arquivo; altere o mês para mudar a fatura.</>}
              </>) : <>Cadastre o <strong>dia de fechamento</strong> do cartão para escolher a fatura. Sem isso, as datas ficam como vieram no arquivo.</>}
            </div>
          </div>

          {cicloEf && (
            <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", margin: "-2px 0 10px", fontSize: 12 }}>
              <span style={{ color: t.textMuted, fontWeight: 600 }}>Lançar as despesas com a data de:</span>
              <select value={modoData} onChange={(e) => setModoData(e.target.value)} style={{ ...selectStyle(t), width: "auto", padding: "5px 8px" }}>
                <option value="vencimento">{cicloEf.venc ? `Vencimento da fatura (${dataBR(cicloEf.venc)})` : `Fechamento da fatura (${dataBR(cicloEf.fim)}) — cartão sem dia de vencimento`}</option>
                <option value="fechamento">Fechamento da fatura ({dataBR(cicloEf.fim)})</option>
                <option value="compra">Data da compra (como no arquivo{mesFatura ? ", encaixada no ciclo" : ""})</option>
              </select>
              <span style={{ color: t.textMuted }}>{modoData === "compra" ? "" : "Todas as despesas da fatura ficam nessa mesma data; as parcelas futuras seguem mês a mês."}</span>
            </div>
          )}

          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(260px, 1fr))", gap: 10, marginBottom: 10 }}>
            <Field label="Categoria para linhas sem sugestão" t={t} icon={<Tags size={14} />}>
              <select value={catPadrao} onChange={(e) => setCatPadrao(e.target.value)} style={selectStyle(t)}>
                <option value="">Selecione…</option>
                {opcoesCat.map((o) => <option key={o.v} value={o.v}>{o.label}</option>)}
              </select>
            </Field>
            <div style={{ display: "flex", flexDirection: "column", gap: 6, justifyContent: "center" }}>
              <label style={{ display: "flex", alignItems: "flex-start", gap: 8, fontSize: 12, cursor: "pointer", lineHeight: 1.4 }}>
                <input type="checkbox" checked={futuras} onChange={(e) => setFuturas(e.target.checked)} style={{ marginTop: 2 }} />
                <span>Cadastrar todas as parcelas futuras das compras parceladas (as já cadastradas são puladas){futuras ? ` (até +${nFuturas} lançamento(s))` : ""}</span>
              </label>
              <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12 }}>
                <span style={{ color: t.textMuted, whiteSpace: "nowrap" }}>Banco da fatura:</span>
                <select value={bancoManual} onChange={(e) => setBancoManual(e.target.value)} style={{ ...selectStyle(t), padding: "4px 8px", fontSize: 12 }}>
                  <option value="">Automático ({leitura.banco})</option>
                  {["Nubank", "Mercado Pago", "Inter", "Nomad", "Rico", "PicPay", "Itaú", "Bradesco", "Santander", "C6 Bank", "Banco do Brasil", "Caixa", "Outro"].map((b) => <option key={b} value={b}>{b}</option>)}
                </select>
              </label>
              {!leitura.pdf && (
                <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12, cursor: "pointer" }}>
                  <input type="checkbox" checked={inverterSinal} onChange={(e) => setInverterSinal(e.target.checked)} />
                  Neste banco, compras aparecem como valor negativo (inverte os sinais)
                </label>
              )}
            </div>
          </div>

          <div style={{ maxHeight: 340, overflow: "auto", border: `1px solid ${t.border}`, borderRadius: 10 }} className="scrollbar">
            <table style={{ width: "100%", minWidth: 800, borderCollapse: "collapse", fontSize: 12 }}>
              <thead style={{ position: "sticky", top: 0, background: t.surface, zIndex: 1 }}>
                <tr><th style={{ ...th, width: 30 }}></th><th style={th}>Data</th><th style={th}>Descrição</th><th style={{ ...th, textAlign: "right" }}>Valor</th><th style={th}>Parcela</th><th style={{ ...th, minWidth: 210 }}>Categoria</th><th style={th}>Situação</th></tr>
              </thead>
              <tbody>
                {linhas.map((L) => {
                  const compra = L.tipoLinha === "compra";
                  const on = marcada(L);
                  const cv = catDe(L);
                  return (
                    <tr key={L.linha} style={{ opacity: compra ? 1 : 0.6, background: on && !cv ? `${t.danger}0D` : "transparent" }}>
                      <td style={td}>{compra && <input type="checkbox" checked={on} onChange={() => alternar(L)} aria-label={`Importar ${L.nome}`} />}</td>
                      <td className="mono" style={{ ...td, whiteSpace: "nowrap" }}>{dataBR(L.dataEf)}{L.dataEf !== L.data && <div style={{ fontSize: 10, color: t.accent }} title={`Data original: ${dataBR(L.data)}`}>ajustada (era {dataBR(L.data)})</div>}</td>
                      <td style={{ ...td, minWidth: 210, maxWidth: 260, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={L.titulo}>
                        {compra ? (
                          <input
                            defaultValue={L.nome} key={`${L.linha}-${L.nome}`} aria-label={`Descrição de ${L.titulo}`}
                            onBlur={(e) => { const v = e.target.value.trim(); if (v !== L.nome) setDescEdit((p) => ({ ...p, [L.linha]: v })); }}
                            onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }}
                            style={{ ...celInput(t), width: "100%", border: `1px solid ${t.border}`, borderRadius: 7, padding: "4px 6px" }}
                          />
                        ) : L.titulo}
                      </td>
                      <td className="mono" style={{ ...td, textAlign: "right", whiteSpace: "nowrap", color: compra ? t.text : "#1BAF7A" }}>{compra ? fmtBRL(L.valorAbs) : `+ ${fmtBRL(L.valorAbs)}`}</td>
                      <td style={{ ...td, whiteSpace: "nowrap", color: t.textMuted }}>{compra && L.parcelaTotal > 1 ? `${L.parcelaAtual}/${L.parcelaTotal}` : compra ? "À vista" : "—"}</td>
                      <td style={td}>
                        {compra ? (
                          <select value={cv} onChange={(e) => setCatLinha((p) => ({ ...p, [L.linha]: e.target.value }))} style={{ ...celInput(t), width: "100%", minWidth: 190, border: `1px solid ${t.border}`, borderRadius: 7, padding: "4px 6px", colorScheme: t.mode === "dark" ? "dark" : "light" }}>
                            <option value="">Escolha…</option>
                            {opcoesCat.map((o) => <option key={o.v} value={o.v}>{o.label}</option>)}
                          </select>
                        ) : <span style={{ color: t.textMuted }}>—</span>}
                      </td>
                      <td style={{ ...td, fontSize: 11.5, minWidth: 150 }}>
                        {L.tipoLinha === "pagamento" ? <span style={{ color: t.textMuted }}>Pagamento da fatura — ignorado</span>
                          : L.tipoLinha === "credito" ? <span style={{ color: t.accent }}>Crédito/estorno — use o campo Estorno ao pagar</span>
                          : L.duplicada ? <span style={{ color: t.accent }}>{L.duplicada}</span>
                          : L.antecKey ? <span style={{ color: t.accent }}>Antecipação — confirme abaixo</span>
                          : L.sugestao && catLinha[L.linha] === undefined ? <span style={{ color: "#1BAF7A" }}>✓ categoria do histórico</span>
                          : <span style={{ color: "#1BAF7A" }}>✓ pronta</span>}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          {antecipacoes.length > 0 && (
            <div style={{ marginTop: 10, border: `1px solid ${t.accent}`, background: `${t.accent}12`, borderRadius: 10, padding: "10px 12px" }}>
              <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 6, display: "flex", alignItems: "center", gap: 6 }}><AlertTriangle size={14} color={t.accent} /> Possível antecipação de parcelas — confirme</div>
              {antecipacoes.map(([k, arr]) => {
                const nums = arr.map((x) => x.parcelaAtual).sort((a, b) => a - b);
                const desc = leitura.itens.filter((it) => /ANTECIPACAO/.test(semAcento(it.titulo)) && it.valor < 0 && semAcento(it.titulo).includes(semAcento(arr[0].nome)));
                const manter = !antecNao.has(k);
                return (
                  <label key={k} style={{ display: "flex", alignItems: "flex-start", gap: 8, fontSize: 12, cursor: "pointer", lineHeight: 1.45, padding: "3px 0" }}>
                    <input type="checkbox" checked={manter} onChange={() => setAntecNao((p) => { const n = new Set(p); n.has(k) ? n.delete(k) : n.add(k); return n; })} style={{ marginTop: 2 }} />
                    <span><strong>{arr[0].nome}</strong>: parcelas {nums.map((n) => `${n}/${arr[0].parcelaTotal}`).join(" e ")} na mesma fatura ({fmtBRL(arr[0].valorAbs)} cada){desc.length ? <> · desconto de antecipação {fmtBRL(desc.reduce((s2, d) => s2 + Math.abs(d.valor), 0))}</> : null}. <strong>{manter ? "Manter todas as parcelas" : "Importar só a primeira parcela"}</strong></span>
                  </label>
                );
              })}
            </div>
          )}
          {semCategoria.length > 0 && <p style={{ fontSize: 11.5, color: t.danger, margin: "8px 0 0" }}>{semCategoria.length} despesa(s) sem categoria: escolha uma categoria padrão acima ou uma por linha.</p>}
          {creditos.length > 0 && <p style={{ fontSize: 11.5, color: t.textMuted, margin: "8px 0 0", lineHeight: 1.5 }}>Créditos e estornos não viram despesa. Ao pagar a fatura em “Dar baixa em lote”, informe {fmtBRL(totalCreditos)} no campo <strong>Estorno</strong> para o valor pago bater com o banco.</p>}

          <div style={{ display: "flex", gap: 8, marginTop: 14 }}>
            <button onClick={() => { setEtapa(1); setLeitura(null); }} style={{ ...btnGhost(t), flex: 1, justifyContent: "center" }}>Escolher outro arquivo</button>
            <button disabled={!pronto} onClick={confirmar} style={{ ...btnPrimary(t), flex: 2, justifyContent: "center", opacity: pronto ? 1 : 0.5 }}>
              <Upload size={15} /> Importar {selecionadas.length + nFuturas} lançamento(s) · {fmtBRL(totalSel)}
            </button>
          </div>
        </>
      )}

      {etapa === 3 && resultado && (
        <div style={{ textAlign: "center", padding: "10px 0" }}>
          <PartyPopper size={30} color={desfeita ? t.textMuted : t.primary} style={{ marginBottom: 10 }} />
          {desfeita ? (
            <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 14 }}>Importação desfeita. Os {resultado.total} lançamento(s) foram removidos.</div>
          ) : (<>
            <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 6 }}>{resultado.total} lançamento(s) importado(s) no cartão!</div>
            <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 16, lineHeight: 1.6 }}>
              {resultado.linhas} despesa(s) da fatura · {fmtBRL(resultado.totalValor)}
              {resultado.nCreditos > 0 ? <><br />Lembrete: {fmtBRL(resultado.creditos)} em créditos/estornos para informar no campo Estorno ao pagar a fatura.</> : null}
            </div>
            <button onClick={() => { onDesfazer(resultado.importacaoId); setDesfeita(true); }} style={{ ...btnGhost(t), width: "100%", justifyContent: "center", marginBottom: 8, color: t.danger }}><Trash2 size={14} /> Desfazer importação</button>
          </>)}
          <button onClick={onClose} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center" }}>Concluir</button>
        </div>
      )}
    </ModalShell>
  );
}

function ModalImportar({ t, db, onClose, onImportar }) {
  const [etapa, setEtapa] = useState(1); // 1 upload | 2 mapear | 3 resultado
  const [headers, setHeaders] = useState([]);
  const [linhas, setLinhas] = useState([]);
  const [nomeArquivo, setNomeArquivo] = useState("");
  const [colTipo, setColTipo] = useState("");
  const [colDescricao, setColDescricao] = useState("");
  const [colValor, setColValor] = useState("");
  const [colData, setColData] = useState("");
  const [colCategoria, setColCategoria] = useState("");
  const [inferirTipoPeloSinal, setInferirTipoPeloSinal] = useState(false);
  const [contaDestinoId, setContaDestinoId] = useState("");
  const [marcarConcluido, setMarcarConcluido] = useState(true);
  const [erro, setErro] = useState("");
  const [resultado, setResultado] = useState(null);

  const contasAtivas = db.contas.filter((c) => c.status === "ativo");

  const lerArquivo = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setErro("");
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", cellDates: true });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
      if (json.length < 2) { setErro("A planilha parece estar vazia."); return; }
      const hdrs = json[0].map((h) => String(h || "").trim());
      const dados = json.slice(1).filter((row) => row.some((c) => c !== "" && c !== null && c !== undefined));
      setHeaders(hdrs);
      setLinhas(dados);
      setNomeArquivo(file.name);
      const acha = (padroes) => hdrs.findIndex((h) => padroes.some((p) => h.toLowerCase().includes(p)));
      const iDesc = acha(["descri", "hist", "memo"]);
      const iValor = acha(["valor", "montante", "amount"]);
      const iData = acha(["data", "date"]);
      const iTipo = acha(["tipo"]);
      const iCat = acha(["categ"]);
      if (iDesc >= 0) setColDescricao(hdrs[iDesc]);
      if (iValor >= 0) setColValor(hdrs[iValor]);
      if (iData >= 0) setColData(hdrs[iData]);
      if (iTipo >= 0) setColTipo(hdrs[iTipo]); else setInferirTipoPeloSinal(true);
      if (iCat >= 0) setColCategoria(hdrs[iCat]);
      setEtapa(2);
    } catch (err) {
      setErro("Não foi possível ler esse arquivo. Confirme que é um .xlsx válido.");
    }
  };

  const idx = (colName) => headers.indexOf(colName);

  const linhasProcessadas = () => {
    const iDesc = idx(colDescricao), iValor = idx(colValor), iData = idx(colData), iTipo = idx(colTipo), iCat = idx(colCategoria);
    return linhas.map((row) => {
      const valorBruto = iValor >= 0 ? parseValorCelula(row[iValor]) : 0;
      let tipo;
      if (inferirTipoPeloSinal) tipo = valorBruto < 0 ? "Despesa" : "Receita";
      else {
        const tv = iTipo >= 0 ? String(row[iTipo] || "").toLowerCase() : "";
        tipo = (tv.includes("rec") || tv.includes("cred") || tv.includes("entrada")) ? "Receita" : "Despesa";
      }
      return {
        tipo,
        descricao: aplicaCaixa((iDesc >= 0 ? String(row[iDesc] || "").trim() : "") || "IMPORTADO"),
        valor: Math.abs(valorBruto),
        data: iData >= 0 ? parseDataCelula(row[iData]) : null,
        categoriaNome: iCat >= 0 ? String(row[iCat] || "").trim() : ""
      };
    }).filter((r) => r.valor > 0 && r.data);
  };

  const podeMapear = colDescricao && colValor && colData && contaDestinoId && (colTipo || inferirTipoPeloSinal);

  const confirmarImportacao = () => {
    const processadas = linhasProcessadas();
    onImportar({ linhas: processadas, contaDestinoId, marcarConcluido, nomeArquivo });
    setResultado({ total: processadas.length, ignoradas: linhas.length - processadas.length });
    setEtapa(3);
  };

  return (
    <ModalShell t={t} title="Importar Transações" onClose={onClose}>
      {etapa === 1 && (
        <>
          <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 14 }}>Envie a planilha (.xlsx) exportada do seu programa atual. Na próxima etapa você indica qual coluna é qual — não precisa ter um formato específico.</p>
          <label style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 8, border: `1.5px dashed ${t.border}`, borderRadius: 12, padding: "28px 16px", cursor: "pointer", color: t.textMuted }}>
            <Upload size={22} />
            <span style={{ fontSize: 12.5 }}>Clique para escolher o arquivo .xlsx</span>
            <input type="file" accept=".xlsx,.xls" onChange={lerArquivo} style={{ display: "none" }} />
          </label>
          {erro && <div style={{ color: t.danger, fontSize: 12, marginTop: 10 }}>{erro}</div>}
        </>
      )}

      {etapa === 2 && (
        <>
          <p style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 10 }}>{nomeArquivo} — {linhas.length} linha(s) encontradas. Diga qual coluna é qual:</p>

          <Field label="Coluna: Descrição" t={t} icon={<Receipt size={14} />}>
            <select value={colDescricao} onChange={(e) => setColDescricao(e.target.value)} style={selectStyle(t)}>
              <option value="">Selecione…</option>
              {headers.map((h) => <option key={h} value={h}>{h}</option>)}
            </select>
          </Field>
          <Field label="Coluna: Valor" t={t} icon={<span className="mono" style={{ fontSize: 12 }}>R$</span>}>
            <select value={colValor} onChange={(e) => setColValor(e.target.value)} style={selectStyle(t)}>
              <option value="">Selecione…</option>
              {headers.map((h) => <option key={h} value={h}>{h}</option>)}
            </select>
          </Field>
          <Field label="Coluna: Data" t={t} icon={<Calendar size={14} />}>
            <select value={colData} onChange={(e) => setColData(e.target.value)} style={selectStyle(t)}>
              <option value="">Selecione…</option>
              {headers.map((h) => <option key={h} value={h}>{h}</option>)}
            </select>
          </Field>

          <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12, margin: "4px 0 10px", cursor: "pointer" }}>
            <input type="checkbox" checked={inferirTipoPeloSinal} onChange={(e) => setInferirTipoPeloSinal(e.target.checked)} />
            Minha planilha não tem coluna de tipo — usar o sinal do valor (negativo = despesa)
          </label>

          {!inferirTipoPeloSinal && (
            <Field label="Coluna: Tipo (Receita/Despesa)" t={t} icon={<ArrowLeftRight size={14} />}>
              <select value={colTipo} onChange={(e) => setColTipo(e.target.value)} style={selectStyle(t)}>
                <option value="">Selecione…</option>
                {headers.map((h) => <option key={h} value={h}>{h}</option>)}
              </select>
            </Field>
          )}

          <Field label="Coluna: Categoria (opcional)" t={t} icon={<Tags size={14} />}>
            <select value={colCategoria} onChange={(e) => setColCategoria(e.target.value)} style={selectStyle(t)}>
              <option value="">Nenhuma</option>
              {headers.map((h) => <option key={h} value={h}>{h}</option>)}
            </select>
          </Field>
          {colCategoria && <p style={{ fontSize: 11, color: t.textMuted, margin: "-8px 0 12px" }}>Categorias que ainda não existem são criadas automaticamente.</p>}

          <Field label="Importar para a conta" t={t} icon={<Wallet size={14} />}>
            <select value={contaDestinoId} onChange={(e) => setContaDestinoId(e.target.value)} style={selectStyle(t)}>
              <option value="">Selecione…</option>
              {contasAtivas.map((c) => <option key={c.id} value={c.id}>{c.nomeConta}</option>)}
            </select>
          </Field>
          {contasAtivas.length === 0 && <p style={{ fontSize: 11, color: t.danger, margin: "-8px 0 12px" }}>Cadastre uma conta antes de importar.</p>}

          <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12, margin: "6px 0 16px", cursor: "pointer" }}>
            <input type="checkbox" checked={marcarConcluido} onChange={(e) => setMarcarConcluido(e.target.checked)} />
            Marcar tudo como já pago/recebido (histórico)
          </label>

          <div style={{ display: "flex", gap: 8 }}>
            <button onClick={() => setEtapa(1)} style={{ ...btnGhost(t), flex: 1 }}>Voltar</button>
            <button disabled={!podeMapear} onClick={confirmarImportacao} style={{ ...btnPrimary(t), flex: 2, justifyContent: "center", opacity: podeMapear ? 1 : 0.5 }}>
              <Upload size={15} /> Importar {linhasProcessadas().length} lançamento(s)
            </button>
          </div>
        </>
      )}

      {etapa === 3 && resultado && (
        <div style={{ textAlign: "center", padding: "10px 0" }}>
          <PartyPopper size={30} color={t.primary} style={{ marginBottom: 10 }} />
          <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 6 }}>{resultado.total} lançamento(s) importado(s)!</div>
          {resultado.ignoradas > 0 && <div style={{ fontSize: 12, color: t.textMuted, marginBottom: 16 }}>{resultado.ignoradas} linha(s) foram ignoradas por falta de valor ou data válidos.</div>}
          <button onClick={onClose} style={{ ...btnPrimary(t), width: "100%", justifyContent: "center" }}>Concluir</button>
        </div>
      )}
    </ModalShell>
  );
}

const CORES_FONTE = [["", "Padrão"], ["#000000", "Preto"], ["#2B2D31", "Grafite"], ["#14305C", "Azul-marinho"], ["#1F4D3A", "Verde-escuro"], ["#4A3426", "Marrom"], ["#5A1F2B", "Vinho"]];
const CORES_MENU = [["", "Padrão"], ["#000000", "Preto"], ["#14305C", "Azul-marinho"], ["#1F4D3A", "Verde"], ["#5A1F2B", "Vinho"], ["#3B2A6B", "Roxo"], ["#E9ECE6", "Claro"]];
const CORES_FONTE_MENU = [["", "Automática"], ["#FFFFFF", "Branca"], ["#E9C46A", "Dourada"], ["#9FD3FF", "Azul-claro"], ["#1B1D21", "Escura"]];

const CORES_DESTAQUE = [["", "Padrão"], ["#2A5CAA", "Azul-royal"], ["#0F766E", "Verde-petróleo"], ["#1B8A5A", "Esmeralda"], ["#6D28D9", "Violeta"], ["#9B2C4A", "Vinho"], ["#C2410C", "Laranja-queimado"], ["#111827", "Grafite"]];
const TEMAS_PRONTOS = [
  { nome: "Clássico", menu: "", destaque: "", raio: "padrao", sombra: "padrao" },
  { nome: "Executivo", menu: "#14305C", destaque: "#2A5CAA", raio: "padrao", sombra: "padrao" },
  { nome: "Grafite", menu: "#1F2328", destaque: "#0F766E", raio: "padrao", sombra: "padrao" },
  { nome: "Esmeralda", menu: "#1F4D3A", destaque: "#1B8A5A", raio: "padrao", sombra: "padrao" },
  { nome: "Vinho", menu: "#5A1F2B", destaque: "#9B2C4A", raio: "padrao", sombra: "padrao" },
  { nome: "Minimalista", menu: "#E9ECE6", destaque: "#111827", raio: "reto", sombra: "nenhuma" }
];
function Segmentado({ t, opcoes, valor, onChange }) {
  return (
    <div style={{ display: "inline-flex", gap: 3, background: t.surfaceAlt, padding: 3, borderRadius: 9, flexWrap: "wrap" }}>
      {opcoes.map(([v, nome]) => (
        <button key={String(v)} type="button" onClick={() => onChange(v)} style={{ padding: "5px 12px", borderRadius: 7, border: "none", fontSize: 12, fontWeight: 600, cursor: "pointer", background: String(valor) === String(v) ? t.surface : "transparent", color: String(valor) === String(v) ? t.text : t.textMuted, boxShadow: String(valor) === String(v) ? t.shadow : "none" }}>{nome}</button>
      ))}
    </div>
  );
}
function SeletorCor({ t, titulo, descricao, opcoes, valor, corPadrao, contrasteCom, rotuloPadrao, onEscolher }) {
  const [rascunho, setRascunho] = useState(valor || corPadrao);
  useEffect(() => { setRascunho(valor || corPadrao); }, [valor, corPadrao]);
  const nomeAtual = !valor ? (rotuloPadrao || "Padrão") : ((opcoes.find(([c]) => c.toLowerCase() === valor.toLowerCase()) || [])[1] || "Personalizada");
  const poucoContraste = !!(valor && contrasteCom && hexOk(valor) && contrasteHex(valor, contrasteCom) < 3.5);
  const diferente = hexOk(rascunho) && rascunho.toLowerCase() !== (valor || corPadrao).toLowerCase();
  return (
    <div>
      <div style={{ display: "flex", alignItems: "baseline", justifyContent: "space-between", gap: 8 }}>
        <span style={{ fontSize: 13, fontWeight: 600 }}>{titulo}</span>
        <span style={{ fontSize: 11, color: t.textMuted }}>{nomeAtual}</span>
      </div>
      <div style={{ fontSize: 11, color: t.textMuted, margin: "2px 0 8px" }}>{descricao}</div>
      <div style={{ display: "flex", gap: 7, flexWrap: "wrap", alignItems: "center" }}>
        {opcoes.map(([cor, nome]) => {
          const sel = (valor || "").toLowerCase() === cor.toLowerCase();
          return (
            <button key={nome} type="button" title={nome} aria-label={`${titulo}: ${nome}`} onClick={() => onEscolher(cor)}
              style={{ width: 28, height: 28, borderRadius: 14, background: cor || corPadrao, border: `1px solid ${t.border}`, outline: sel ? `2px solid ${t.primary}` : "none", outlineOffset: 2, padding: 0, display: "flex", alignItems: "center", justifyContent: "center", color: cor ? (luminanciaHex(cor) > 0.45 ? "#000" : "#fff") : (luminanciaHex(corPadrao) > 0.45 ? "#000" : "#fff"), fontSize: 9, fontWeight: 700 }}>
              {!cor ? "A" : ""}
            </button>
          );
        })}
        <label title="Escolher outra cor" style={{ display: "inline-flex", alignItems: "center", gap: 6, marginLeft: 4 }}>
          <input type="color" value={hexOk(rascunho) ? rascunho : "#000000"} onChange={(e) => setRascunho(e.target.value)} style={{ width: 30, height: 28, padding: 0, border: `1px solid ${t.border}`, borderRadius: 7, background: "transparent", cursor: "pointer" }} />
        </label>
        {diferente && <button type="button" onClick={() => onEscolher(rascunho)} style={{ ...btnGhost(t), padding: "4px 10px", fontSize: 12 }}>Aplicar</button>}
      </div>
      {poucoContraste && <div style={{ fontSize: 11, color: t.danger, marginTop: 6 }}>Pouco contraste com o fundo: o texto pode ficar difícil de ler.</div>}
    </div>
  );
}

const ConfigView = React.memo(function ConfigView({ t, session, theme, toggleTheme, db, onChange }) {
  const [modalImportar, setModalImportar] = useState(false);
  const [modalImportarModelo, setModalImportarModelo] = useState(false);
  const [modalImportarFatura, setModalImportarFatura] = useState(false);
  const [modalReset, setModalReset] = useState(false);
  const [erroBackup, setErroBackup] = useState("");
  const [confirmandoRestaurar, setConfirmandoRestaurar] = useState(null); // dados pendentes de confirmação
  const [statusNotificacao, setStatusNotificacao] = useState("carregando"); // carregando | indisponivel | negado | desligado | ligando | ligado | erro
  const [erroNotificacao, setErroNotificacao] = useState("");
  const [testeCaixa, setTesteCaixa] = useState("");
  const ap = getAparencia(db);
  const salvarAparencia = (patch, detalhe) => {
    onChange({ ...db, aparencia: { ...ap, ...patch } }, { tipoOperacao: "edição", entidade: "Configuração", entidadeId: "aparencia", detalhe });
  };

  useEffect(() => {
    (async () => {
      if (!VAPID_PUBLIC_KEY || !("serviceWorker" in navigator) || !("PushManager" in window) || !("Notification" in window)) {
        setStatusNotificacao("indisponivel");
        return;
      }
      if (Notification.permission === "denied") { setStatusNotificacao("negado"); return; }
      const inscricao = await inscricaoPushAtual().catch(() => null);
      setStatusNotificacao(inscricao ? "ligado" : "desligado");
    })();
  }, []);

  const alternarNotificacoes = async () => {
    setErroNotificacao("");
    if (statusNotificacao === "ligado") {
      setStatusNotificacao("ligando"); // reaproveita o estado de "ocupado" pra desabilitar o botão durante a troca
      await desativarNotificacoesPush().catch(() => {});
      setStatusNotificacao("desligado");
      return;
    }
    setStatusNotificacao("ligando");
    try {
      await ativarNotificacoesPush(session.id);
      setStatusNotificacao("ligado");
    } catch (err) {
      setErroNotificacao(err.message || "Não foi possível ativar as notificações.");
      setStatusNotificacao(Notification.permission === "denied" ? "negado" : "desligado");
    }
  };

  const exportarBackupCompleto = () => {
    const payload = JSON.stringify(db, null, 2);
    const blob = new Blob([payload], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `backup-orcamento-familiar-${hojeISO()}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  };

  const escolherArquivoBackup = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    setErroBackup("");
    try {
      const texto = await file.text();
      const dados = JSON.parse(texto);
      if (!dados || typeof dados !== "object") throw new Error("formato inválido");
      setConfirmandoRestaurar(dados);
    } catch (err) {
      setErroBackup("Não foi possível ler esse arquivo — confira se é um backup .json exportado deste app.");
    }
  };

  const confirmarRestauracao = () => {
    const usuariosAtuais = db.usuarios; // preserva o vínculo com a conta logada (id do Supabase Auth)
    const restaurado = withDefaults({ ...confirmandoRestaurar, usuarios: usuariosAtuais });
    onChange(restaurado, { tipoOperacao: "criação", entidade: "Restauração de Backup", entidadeId: uid(), detalhe: "Dados restaurados a partir de um arquivo de backup" });
    setConfirmandoRestaurar(null);
  };

  const processarImportacaoModelo = ({ importacaoId, transacoes, nomeArquivo, linhasImportadas, rotulo }) => {
    onChange({ ...db, transacoes: [...db.transacoes, ...transacoes] },
      { tipoOperacao: "criação", entidade: "Importação", entidadeId: importacaoId, detalhe: `${transacoes.length} lançamento(s) de ${linhasImportadas} linha(s) ${rotulo ? `da ${rotulo}` : "da planilha modelo"} "${nomeArquivo}"` });
  };
  const desfazerImportacaoModelo = (importacaoId) => {
    const qtd = db.transacoes.filter((tx) => tx.importacaoId === importacaoId).length;
    onChange({ ...db, transacoes: db.transacoes.filter((tx) => tx.importacaoId !== importacaoId) },
      { tipoOperacao: "exclusão", entidade: "Importação", entidadeId: importacaoId, detalhe: `${qtd} lançamento(s) removido(s) — importação da planilha modelo desfeita` });
  };

  const processarImportacao = ({ linhas, contaDestinoId, marcarConcluido, nomeArquivo }) => {
    let categorias = [...db.categorias];
    const acharOuCriarCategoria = (nome, tipo) => {
      if (!nome) return null;
      let cat = categorias.find((c) => c.tipo === tipo && c.nome.trim().toUpperCase() === nome.trim().toUpperCase());
      if (!cat) {
        const cor = CORES[categorias.length % CORES.length];
        cat = { id: uid(), nome: nome.trim().toUpperCase(), tipo, cor, icone: "Tag", status: "ativo" };
        categorias.push(cat);
      }
      return cat.id;
    };

    const contaNome = db.contas.find((c) => c.id === contaDestinoId)?.nomeConta || "";
    const novasTransacoes = linhas.map((l) => {
      const categoriaId = acharOuCriarCategoria(l.categoriaNome, l.tipo);
      return {
        id: uid(), tipo: l.tipo, descricao: l.descricao, valor: l.valor, data: l.data,
        origemTipo: "conta", origemId: contaDestinoId, categoriaId, subcategoriaId: null,
        dataInclusao: l.tipo === "Receita" ? l.data : null, dataRecebimento: l.tipo === "Receita" ? l.data : null,
        status: marcarConcluido ? "concluido" : "pendente",
        dataBaixa: marcarConcluido ? l.data : null,
        contaPagamentoId: marcarConcluido ? contaDestinoId : null
      };
    });

    const next = { ...db, categorias, transacoes: [...db.transacoes, ...novasTransacoes] };
    onChange(next, { tipoOperacao: "criação", entidade: "Importação", entidadeId: uid(), detalhe: `${novasTransacoes.length} lançamento(s) de "${nomeArquivo}" para ${contaNome}` });
  };

  const resetarDados = () => {
    const dbLimpo = { ...DB_DEFAULTS, usuarios: db.usuarios, tema: db.tema, aparencia: db.aparencia };
    onChange(dbLimpo); // sem auditEntry: a própria auditoria também é zerada
    setModalReset(false);
  };

  const alternarPermiteDeletar = () => {
    const novoValor = !db.permiteDeletarMovimentacoes;
    const next = { ...db, permiteDeletarMovimentacoes: novoValor };
    onChange(next, { tipoOperacao: "edição", entidade: "Configuração", entidadeId: "permiteDeletarMovimentacoes", detalhe: `Permitir deletar movimentações → ${novoValor ? "ativado" : "desativado"}` });
  };

  return (
    <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(280px,1fr))", gap: 14 }}>
      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Perfil" icon={UserIcon} />
        <Row t={t} label="Nome" value={session.nome} />
        <Row t={t} label="E-mail" value={session.email} />
        <Row t={t} label="Cadastrado em" value={new Date(session.dataCadastro).toLocaleDateString("pt-BR")} />
        <Row t={t} label="Último acesso" value={session.ultimoAcesso ? new Date(session.ultimoAcesso).toLocaleString("pt-BR") : "—"} />
      </div>
      <div style={{ gridColumn: "1 / -1", background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Aparência" icon={Sun} />
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", paddingBottom: 14, borderBottom: `1px solid ${t.border}`, marginBottom: 14 }}>
          <span style={{ fontSize: 13.5 }}>Tema {theme === "light" ? "Claro" : "Escuro"}</span>
          <button onClick={toggleTheme} style={btnPrimary(t)}>{theme === "light" ? <Moon size={14} /> : <Sun size={14} />} Alternar</button>
        </div>

        <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 12, paddingBottom: 14, borderBottom: `1px solid ${t.border}`, marginBottom: 14 }}>
          <div style={{ minWidth: 0 }}>
            <div style={{ fontSize: 13.5, fontWeight: 600 }}>Escrever tudo em letras maiúsculas</div>
            <div style={{ fontSize: 11.5, color: t.textMuted, marginTop: 3, lineHeight: 1.5 }}>Vale para o que você digitar daqui para frente (nomes, descrições, observações). O que já foi cadastrado não muda.</div>
            <input value={testeCaixa} onChange={(e) => setTesteCaixa(aplicaCaixa(e.target.value))} placeholder="Digite aqui para testar…" style={{ ...inputStyle(t), border: `1px solid ${t.border}`, borderRadius: 8, padding: "7px 10px", fontSize: 12.5, marginTop: 8, maxWidth: 260 }} />
          </div>
          <button role="switch" aria-checked={ap.maiusculas} aria-label="Letras maiúsculas" onClick={() => salvarAparencia({ maiusculas: !ap.maiusculas }, `Letras maiúsculas → ${!ap.maiusculas ? "ligado" : "desligado"}`)}
            style={{ width: 44, height: 25, borderRadius: 14, border: "none", padding: 3, background: ap.maiusculas ? t.primary : t.border, display: "flex", justifyContent: ap.maiusculas ? "flex-end" : "flex-start", flexShrink: 0, transition: "background .15s" }}>
            <span style={{ width: 19, height: 19, borderRadius: 10, background: "#fff", boxShadow: "0 1px 3px rgba(0,0,0,.3)" }} />
          </button>
        </div>

        <div style={{ paddingBottom: 14, borderBottom: `1px solid ${t.border}`, marginBottom: 14 }}>
          <div style={{ fontSize: 13.5, fontWeight: 600 }}>Temas prontos</div>
          <div style={{ fontSize: 11.5, color: t.textMuted, margin: "3px 0 10px" }}>Um clique ajusta menu, cor de destaque, cantos e sombras. Depois você ainda pode mexer em cada item.</div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            {TEMAS_PRONTOS.map((tp) => {
              const ativo = (ap.corMenu || "") === tp.menu && (ap.corDestaque || "") === tp.destaque && (ap.raio || "padrao") === tp.raio && (ap.sombra || "padrao") === tp.sombra;
              return (
                <button key={tp.nome} type="button" onClick={() => salvarAparencia({ corMenu: tp.menu, corFonteMenu: "", corDestaque: tp.destaque, raio: tp.raio, sombra: tp.sombra }, `Tema pronto → ${tp.nome}`)}
                  style={{ display: "flex", alignItems: "center", gap: 8, padding: "7px 12px", borderRadius: 10, border: `1px solid ${ativo ? t.primary : t.border}`, background: ativo ? `${t.primary}14` : t.surface, color: t.text, fontSize: 12.5, fontWeight: 600, cursor: "pointer" }}>
                  <span style={{ display: "inline-flex", borderRadius: 6, overflow: "hidden", border: `1px solid ${t.border}` }}>
                    <span style={{ width: 14, height: 18, background: tp.menu || THEME[theme].sidebarBg }} />
                    <span style={{ width: 14, height: 18, background: tp.destaque || THEME[theme].primary }} />
                  </span>
                  {tp.nome}
                </button>
              );
            })}
          </div>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(250px, 1fr))", gap: 18, paddingBottom: 14, borderBottom: `1px solid ${t.border}`, marginBottom: 14 }}>
          <SeletorCor t={t} titulo="Cor de destaque" descricao="Botões, links, abas e gráficos principais." opcoes={CORES_DESTAQUE} valor={ap.corDestaque} corPadrao={THEME[theme].primary}
            onEscolher={(c) => salvarAparencia({ corDestaque: c }, `Cor de destaque → ${c || "padrão"}`)} />
          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            <div><div style={{ fontSize: 13, fontWeight: 600, marginBottom: 6 }}>Cantos dos cards</div>
              <Segmentado t={t} valor={ap.raio || "padrao"} onChange={(v) => salvarAparencia({ raio: v }, `Cantos → ${v}`)} opcoes={[["reto", "Retos"], ["padrao", "Padrão"], ["redondo", "Arredondados"]]} /></div>
            <div><div style={{ fontSize: 13, fontWeight: 600, marginBottom: 6 }}>Sombras</div>
              <Segmentado t={t} valor={ap.sombra || "padrao"} onChange={(v) => salvarAparencia({ sombra: v }, `Sombras → ${v}`)} opcoes={[["nenhuma", "Sem sombra"], ["padrao", "Suaves"], ["forte", "Marcadas"]]} /></div>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            <div><div style={{ fontSize: 13, fontWeight: 600, marginBottom: 6 }}>Tamanho da interface</div>
              <Segmentado t={t} valor={Number(ap.zoom) || 100} onChange={(v) => salvarAparencia({ zoom: v }, `Tamanho da interface → ${v}%`)} opcoes={[[90, "Compacto"], [100, "Normal"], [110, "Grande"], [120, "Maior"]]} /></div>
            <div><div style={{ fontSize: 13, fontWeight: 600, marginBottom: 6 }}>Estilo da letra</div>
              <Segmentado t={t} valor={ap.fonte || "padrao"} onChange={(v) => salvarAparencia({ fonte: v }, `Estilo da letra → ${v}`)} opcoes={[["padrao", "Padrão"], ["sistema", "Sistema"], ["moderna", "Moderna"], ["classica", "Clássica"]]} /></div>
          </div>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(250px, 1fr))", gap: 18, alignItems: "start" }}>
          <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
            <SeletorCor t={t} titulo="Cor das fontes" descricao="Cor do texto de todas as telas." opcoes={CORES_FONTE} valor={ap.corFonte} corPadrao={THEME[theme].text} contrasteCom={THEME[theme].surface}
              onEscolher={(c) => salvarAparencia({ corFonte: c }, `Cor das fontes → ${c || "padrão"}`)} />
            <SeletorCor t={t} titulo="Cor do menu lateral" descricao="Fundo da barra à esquerda." opcoes={CORES_MENU} valor={ap.corMenu} corPadrao={THEME[theme].sidebarBg}
              onEscolher={(c) => salvarAparencia({ corMenu: c, corFonteMenu: "" }, `Cor do menu lateral → ${c || "padrão"}`)} />
            <SeletorCor t={t} titulo="Cor da fonte do menu" descricao="Automática escolhe branco ou preto conforme o fundo." opcoes={CORES_FONTE_MENU} valor={ap.corFonteMenu} corPadrao={t.sidebarText} contrasteCom={t.sidebarBg} rotuloPadrao="Automática"
              onEscolher={(c) => salvarAparencia({ corFonteMenu: c }, `Cor da fonte do menu → ${c || "automática"}`)} />
          </div>
          <div>
            <div style={{ fontSize: 12.5, fontWeight: 600, marginBottom: 8 }}>Pré-visualização</div>
            <div style={{ display: "flex", border: `1px solid ${t.border}`, borderRadius: 12, overflow: "hidden", height: 190 }}>
              <div style={{ width: 118, background: t.sidebarBg, color: t.sidebarText, padding: "12px 8px", display: "flex", flexDirection: "column", gap: 4, flexShrink: 0 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 6, padding: "0 4px 10px", fontSize: 11, fontWeight: 700 }}>
                  <span style={{ width: 18, height: 18, borderRadius: 5, background: t.primary, display: "inline-flex", alignItems: "center", justifyContent: "center" }}><Landmark size={10} color={t.primaryText} /></span> Orçamento
                </div>
                {[["Painel Geral", true], ["Transações", false], ["Metas", false], ["Relatórios", false]].map(([nome, ativo]) => (
                  <div key={nome} style={{ fontSize: 11, padding: "6px 8px", borderRadius: 7, background: ativo ? t.sidebarActiveBg : "transparent", color: ativo ? t.sidebarActiveText : t.sidebarText, fontWeight: 500 }}>{nome}</div>
                ))}
                <div style={{ marginTop: "auto", fontSize: 10, color: t.sidebarMuted, padding: "0 4px" }}>‹ Recolher</div>
              </div>
              <div style={{ flex: 1, background: t.bg, padding: 12, minWidth: 0 }}>
                <div style={{ fontSize: 13, fontWeight: 700, color: t.text }}>Transações</div>
                <div style={{ fontSize: 11, color: t.textMuted, marginTop: 2 }}>Texto secundário de exemplo</div>
                <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 9, padding: "8px 10px", marginTop: 10 }}>
                  <div style={{ fontSize: 12, color: t.text }}>{aplicaCaixa("Supermercado")}</div>
                  <div style={{ fontSize: 10.5, color: t.textMuted }}>{aplicaCaixa("Variável")} · 05/12/2026</div>
                  <div className="mono" style={{ fontSize: 12, fontWeight: 700, color: t.danger, marginTop: 4 }}>− R$ 250,00</div>
                </div>
              </div>
            </div>
            {(ap.corFonte || ap.corMenu || ap.corFonteMenu || ap.corDestaque || (ap.raio && ap.raio !== "padrao") || (ap.sombra && ap.sombra !== "padrao") || (Number(ap.zoom) && Number(ap.zoom) !== 100) || (ap.fonte && ap.fonte !== "padrao")) && (
              <button onClick={() => salvarAparencia({ corFonte: "", corMenu: "", corFonteMenu: "", corDestaque: "", raio: "padrao", sombra: "padrao", zoom: 100, fonte: "padrao" }, "Aparência restaurada ao padrão")} style={{ ...btnGhost(t), marginTop: 10, fontSize: 12.5 }}>
                <RotateCcw size={13} /> Restaurar aparência padrão
              </button>
            )}
          </div>
        </div>
      </div>
      <div style={{ gridColumn: "1 / -1", background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        {(() => {
          const ocultos = new Set(ap.cardsOcultos || []);
          const todos = CARDS_PAINEL.flatMap(([, itens]) => itens.map(([k]) => k));
          const alternarCard = (k) => { const n = new Set(ocultos); n.has(k) ? n.delete(k) : n.add(k); salvarAparencia({ cardsOcultos: [...n] }, `Card do painel "${(CARDS_PAINEL.flatMap(([, i]) => i).find(([x]) => x === k) || [])[1]}" → ${n.has(k) ? "oculto" : "visível"}`); };
          return (
            <>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, flexWrap: "wrap", marginBottom: 4 }}>
                <SectionTitle t={t} title="Cards do painel" icon={SlidersHorizontal} />
                <div style={{ display: "flex", gap: 6 }}>
                  <button onClick={() => salvarAparencia({ cardsOcultos: [] }, "Todos os cards do painel visíveis")} disabled={!ocultos.size} style={{ ...btnGhost(t), fontSize: 12, padding: "6px 11px", opacity: ocultos.size ? 1 : 0.5 }}>Mostrar todos</button>
                  <button onClick={() => salvarAparencia({ cardsOcultos: todos }, "Todos os cards do painel ocultos")} disabled={ocultos.size === todos.length} style={{ ...btnGhost(t), fontSize: 12, padding: "6px 11px", opacity: ocultos.size === todos.length ? 0.5 : 1 }}>Ocultar todos</button>
                </div>
              </div>
              <div style={{ fontSize: 11.5, color: t.textMuted, marginBottom: 12 }}>Escolha o que aparece na tela inicial. Ocultar não apaga nada — os dados continuam salvos e o card volta quando você marcar de novo.</div>
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(240px, 1fr))", gap: 16 }}>
                {CARDS_PAINEL.map(([grupo, itens]) => (
                  <div key={grupo}>
                    <div style={{ fontSize: 11, fontWeight: 700, color: t.textMuted, textTransform: "uppercase", letterSpacing: 0.4, marginBottom: 6 }}>{grupo}</div>
                    {itens.map(([k, nome]) => {
                      const on = !ocultos.has(k);
                      return (
                        <button key={k} type="button" role="switch" aria-checked={on} onClick={() => alternarCard(k)} style={{ width: "100%", display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, padding: "7px 2px", background: "none", border: "none", borderBottom: `1px solid ${t.border}`, color: on ? t.text : t.textMuted, fontSize: 12.5, cursor: "pointer", textAlign: "left" }}>
                          <span>{nome}</span>
                          <span style={{ width: 34, height: 19, borderRadius: 11, padding: 2, background: on ? t.primary : t.border, display: "flex", justifyContent: on ? "flex-end" : "flex-start", flexShrink: 0, transition: "background .15s" }}>
                            <span style={{ width: 15, height: 15, borderRadius: 8, background: "#fff", boxShadow: "0 1px 2px rgba(0,0,0,.3)" }} />
                          </span>
                        </button>
                      );
                    })}
                  </div>
                ))}
              </div>
            </>
          );
        })()}
      </div>
      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Notificações" icon={Bell} />
        {statusNotificacao === "indisponivel" ? (
          <p style={{ fontSize: 12.5, color: t.textMuted, margin: 0 }}>Notificações ainda não configuradas neste app, ou não suportadas neste navegador.</p>
        ) : (
          <>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10 }}>
              <span style={{ fontSize: 13.5 }}>Avisar de vencimentos próximos{statusNotificacao === "ligado" ? " neste aparelho" : ""}</span>
              <button onClick={alternarNotificacoes} disabled={statusNotificacao === "carregando" || statusNotificacao === "ligando" || statusNotificacao === "negado"}
                style={{ ...(statusNotificacao === "ligado" ? btnGhost(t) : btnPrimary(t)), opacity: (statusNotificacao === "carregando" || statusNotificacao === "ligando" || statusNotificacao === "negado") ? 0.6 : 1 }}>
                <Bell size={14} /> {statusNotificacao === "ligado" ? "Desativar" : statusNotificacao === "ligando" ? "Aguarde…" : "Ativar"}
              </button>
            </div>
            {statusNotificacao === "negado" && <p style={{ fontSize: 11.5, color: t.danger, marginTop: 8 }}>Notificações bloqueadas nas permissões do navegador/celular para este site — precisa liberar manualmente lá para ativar aqui.</p>}
            {erroNotificacao && <p style={{ fontSize: 11.5, color: t.danger, marginTop: 8 }}>{erroNotificacao}</p>}
            <p style={{ fontSize: 11, color: t.textMuted, marginTop: 8, marginBottom: 0 }}>
              Precisa ativar em cada aparelho separadamente. No iPhone, só funciona depois de instalar o app na Tela de Início (Compartilhar → Adicionar à Tela de Início) — notificação não chega direto pelo Safari.
            </p>
          </>
        )}
      </div>
      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Backup Completo" icon={FileSpreadsheet} />
        <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 14 }}>
          Baixe um arquivo com todos os seus dados (contas, cartões, transações, investimentos, categorias, metas etc.) para guardar como cópia de segurança — ou para trazer os dados de uma versão anterior deste app.
        </p>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <button onClick={exportarBackupCompleto} style={btnPrimary(t)}>
            <FileSpreadsheet size={14} /> Exportar backup completo
          </button>
          <label style={{ ...btnGhost(t), fontWeight: 600, cursor: "pointer" }}>
            <Upload size={14} /> Importar backup completo
            <input type="file" accept="application/json,.json" onChange={escolherArquivoBackup} style={{ display: "none" }} />
          </label>
        </div>
        {erroBackup && <p style={{ fontSize: 11.5, color: t.danger, marginTop: 10 }}>{erroBackup}</p>}
        <p style={{ fontSize: 11, color: t.textMuted, marginTop: 10 }}>
          Importar um backup <strong>substitui</strong> todos os dados atuais desta conta pelos do arquivo — seu login continua o mesmo.
        </p>
      </div>
      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Importar Dados" icon={Upload} />
        <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 14 }}>
          Já usa outro programa de finanças? Importe o histórico de uma planilha Excel (.xlsx) exportada de lá, sem perder nada.
        </p>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <button onClick={() => setModalImportar(true)} style={btnPrimary(t)}>
            <Upload size={14} /> Importar planilha
          </button>
          <button onClick={() => setModalImportarModelo(true)} style={btnPrimary(t)}>
            <Upload size={14} /> Importar planilha modelo
          </button>
          <button onClick={() => setModalImportarFatura(true)} style={btnPrimary(t)}>
            <CreditCard size={14} /> Importar fatura do cartão
          </button>
        </div>
        <p style={{ fontSize: 11.5, color: t.textMuted, margin: "10px 0 0", lineHeight: 1.5 }}>
          A <strong>planilha modelo</strong> serve para lançar de uma vez despesas e receitas (à vista, parceladas ou fixas) com conta ou cartão, categoria e subcategoria — ideal para cadastrar o ano seguinte. Já a <strong>fatura do cartão</strong> lê direto o CSV/Excel do banco (Nubank reconhecido automaticamente) e lança as compras no cartão escolhido.
        </p>
      </div>
      <div style={{ background: t.surface, border: `1px solid ${t.border}`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Exclusões" icon={Trash2} />
        <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 14 }}>
          Por padrão, transações e movimentações não podem ser apagadas — só editadas ou canceladas, pra preservar o histórico. Ative abaixo se precisar apagar de vez algum lançamento incorreto.
        </p>
        <label style={{ display: "flex", alignItems: "center", gap: 10, background: db.permiteDeletarMovimentacoes ? `${t.primary}15` : t.surfaceAlt, border: `1px solid ${db.permiteDeletarMovimentacoes ? t.primary : t.border}`, borderRadius: 10, padding: "10px 12px", cursor: "pointer" }}>
          <input type="checkbox" checked={!!db.permiteDeletarMovimentacoes} onChange={alternarPermiteDeletar} style={{ width: 16, height: 16, flexShrink: 0 }} />
          <span style={{ fontSize: 12.5, fontWeight: 600, color: db.permiteDeletarMovimentacoes ? t.primary : t.text }}>Permite deletar movimentações</span>
        </label>
        {db.permiteDeletarMovimentacoes && (
          <p style={{ fontSize: 11, color: t.danger, margin: "10px 0 0" }}>Ativado: agora aparecem botões de excluir em transações, aportes/resgates de ativos e atualizações de saldo. Exclusões aqui não têm confirmação em dobro e não voltam.</p>
        )}
      </div>
      <div style={{ background: t.surface, border: `1px solid ${t.danger}55`, borderRadius: 14, padding: 18, boxShadow: t.shadow }}>
        <SectionTitle t={t} title="Zona de Risco" icon={AlertTriangle} />
        <p style={{ fontSize: 12.5, color: t.textMuted, marginBottom: 14 }}>
          Apaga contas, cartões, transações, categorias, metas, orçamentos, ativos e o histórico de auditoria — tudo volta a zero. Seu login continua funcionando. <strong>Não tem como desfazer.</strong>
        </p>
        <button onClick={() => setModalReset(true)} style={{ display: "flex", alignItems: "center", gap: 7, background: t.danger, color: "#fff", border: "none", borderRadius: 10, padding: "9px 16px", fontSize: 13.5, fontWeight: 600 }}>
          <Trash2 size={14} /> Limpar Todos os Dados
        </button>
      </div>
      {modalImportar && <ModalImportar t={t} db={db} onClose={() => setModalImportar(false)} onImportar={processarImportacao} />}
      {modalImportarFatura && <ModalImportarFatura t={t} db={db} onClose={() => setModalImportarFatura(false)} onImportar={processarImportacaoModelo} onDesfazer={desfazerImportacaoModelo} />}
      {modalImportarModelo && <ModalImportarModelo t={t} db={db} onClose={() => setModalImportarModelo(false)} onImportar={processarImportacaoModelo} onDesfazer={desfazerImportacaoModelo} />}
      {modalReset && <ModalConfirmarReset t={t} onClose={() => setModalReset(false)} onConfirmar={resetarDados} />}
      {confirmandoRestaurar && (
        <ModalConfirmarExclusao
          t={t} titulo="Restaurar backup"
          mensagem="Isso vai substituir TODOS os dados atuais desta conta pelos dados do arquivo de backup selecionado."
          textoConfirmar="Restaurar backup" iconeConfirmar={Upload}
          onClose={() => setConfirmandoRestaurar(null)}
          onConfirmar={confirmarRestauracao}
        />
      )}
    </div>
  );
});

/* Modal de confirmação genérico para exclusões permanentes — substitui window.confirm,
   que em alguns navegadores/contextos (ex: PWA instalado, alguns in-app browsers) pode ficar
   sem efeito e fazer o clique parecer que "não faz nada". */
function ModalConfirmarExclusao({ t, titulo, mensagem, textoConfirmar, iconeConfirmar, onClose, onConfirmar }) {
  const Icone = iconeConfirmar || Trash2;
  return (
    <ModalShell t={t} title={titulo || "Excluir de vez"} onClose={onClose}>
      <div style={{ display: "flex", gap: 10, background: `${t.danger}15`, border: `1px solid ${t.danger}40`, borderRadius: 10, padding: "12px 14px", marginBottom: 18 }}>
        <AlertTriangle size={17} color={t.danger} style={{ flexShrink: 0, marginTop: 1 }} />
        <div style={{ fontSize: 12.5, color: t.text }}>{mensagem} Essa ação não pode ser desfeita.</div>
      </div>
      <div style={{ display: "flex", gap: 10 }}>
        <button onClick={onClose} style={{ ...btnGhost(t), flex: 1, justifyContent: "center" }}>Cancelar</button>
        <button onClick={onConfirmar} style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 7, flex: 1, background: t.danger, color: "#fff", border: "none", borderRadius: 10, padding: "10px 16px", fontSize: 13.5, fontWeight: 600 }}>
          <Icone size={14} /> {textoConfirmar || "Excluir de vez"}
        </button>
      </div>
    </ModalShell>
  );
}

function ModalConfirmarReset({ t, onClose, onConfirmar }) {
  const [digitado, setDigitado] = useState("");
  const valido = digitado.trim().toUpperCase() === "LIMPAR";

  return (
    <ModalShell t={t} title="Limpar Todos os Dados" onClose={onClose}>
      <div style={{ display: "flex", gap: 10, background: `${t.danger}15`, border: `1px solid ${t.danger}40`, borderRadius: 10, padding: "12px 14px", marginBottom: 16 }}>
        <AlertTriangle size={17} color={t.danger} style={{ flexShrink: 0, marginTop: 1 }} />
        <div style={{ fontSize: 12.5, color: t.text }}>
          Isso vai apagar <strong>permanentemente</strong> todas as contas, cartões, transações, categorias, subcategorias, metas, orçamentos, ativos, anotações e o histórico de auditoria. Seu login continua funcionando, mas todo o resto começa do zero.
        </div>
      </div>
      <Field label='Digite "LIMPAR" para confirmar' t={t} icon={<Trash2 size={14} />}>
        <input value={digitado} onChange={(e) => setDigitado(e.target.value)} style={inputStyle(t)} placeholder="LIMPAR" autoFocus />
      </Field>
      <button disabled={!valido} onClick={onConfirmar} style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 7, width: "100%", background: t.danger, color: "#fff", border: "none", borderRadius: 10, padding: "10px 16px", fontSize: 13.5, fontWeight: 600, marginTop: 14, opacity: valido ? 1 : 0.5 }}>
        <Trash2 size={15} /> Apagar tudo e recomeçar
      </button>
    </ModalShell>
  );
}

function Row({ t, label, value }) {
  return (
    <div style={{ display: "flex", justifyContent: "space-between", padding: "9px 0", borderBottom: `1px solid ${t.border}`, fontSize: 13 }}>
      <span style={{ color: t.textMuted }}>{label}</span>
      <span style={{ fontWeight: 500 }}>{value}</span>
    </div>
  );
}

export default function App() {
  const [db, setDb] = useState(null);
  const [loading, setLoading] = useState(true);
  const [theme, setTheme] = useState("light");
  const [session, setSession] = useState(null);
  const [authUser, setAuthUser] = useState(null); // usuário retornado pelo Supabase Auth (id, email)
  const [route, setRoute] = useState("dashboard");
  const [veiculoFocoId, setVeiculoFocoId] = useState(null); // veículo a abrir direto ao clicar num lembrete do Dashboard
  useEffect(() => { if (route !== "veiculos") setVeiculoFocoId(null); }, [route]);
  const [intentTransacao, setIntentTransacao] = useState(null); // 'Receita' | 'Despesa' | null
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [mobileOpen, setMobileOpen] = useState(false);
  const [erroConfig, setErroConfig] = useState("");
  const [syncStatus, setSyncStatus] = useState("ok"); // 'ok' | 'salvando' | 'erro' | 'conflito'
  const atualizadoEmRef = useRef(null); // último atualizado_em conhecido, usado para detectar sobrescrita por outra aba/aparelho
  const ultimoDbRef = useRef(null); // guarda o último "next" para permitir "tentar novamente" após erro de rede
  const filaSalvamentoRef = useRef(Promise.resolve()); // serializa os salvamentos desta aba (ver persist abaixo)

  const montarSessao = (usuarioAuth, dados) => {
    const perfil = (dados.usuarios || []).find((u) => u.id === usuarioAuth.id) || (dados.usuarios || [])[0];
    return {
      id: usuarioAuth.id,
      nome: perfil?.nome || usuarioAuth.email.split("@")[0],
      email: usuarioAuth.email,
      dataCadastro: perfil?.dataCadastro || usuarioAuth.created_at,
      ultimoAcesso: nowISO()
    };
  };

  // Ao carregar: se já existir uma sessão do Supabase Auth ativa (ex: recarregou a página), reaproveita e busca os dados na nuvem.
  useEffect(() => {
    if (!SUPABASE_CONFIGURADO) { setLoading(false); return; }
    (async () => {
      const { data: { session: sessaoAuth } } = await supabase.auth.getSession();
      if (sessaoAuth?.user) {
        try {
          const { dados, atualizadoEm } = await carregarDadosNuvem(sessaoAuth.user);
          atualizadoEmRef.current = atualizadoEm;
          setAuthUser(sessaoAuth.user);
          setDb(dados);
          setTheme(dados.tema || "light");
          setSession(montarSessao(sessaoAuth.user, dados));
        } catch (e) {
          console.error("Falha ao carregar dados da nuvem:", e);
        }
      }
      setLoading(false);
    })();
  }, []);

  const persist = useCallback((next) => {
    setDb(next);
    ultimoDbRef.current = next;
    if (!authUser) return Promise.resolve();
    setSyncStatus("salvando");
    // Encadeia este salvamento depois do anterior (desta mesma aba). Sem isso, duas mudanças em sequência
    // rápida (ex: dois campos editados um logo depois do outro) disparavam dois salvamentos em paralelo,
    // e o segundo lia o atualizado_em antigo antes do primeiro terminar — parecendo um conflito com "outro
    // aparelho" mesmo sendo a mesma aba. Encadeando, cada salvamento só começa depois do anterior confirmar,
    // sempre com o atualizado_em mais recente.
    const vez = filaSalvamentoRef.current.then(async () => {
      const resultado = await salvarDadosNuvem(authUser.id, next, atualizadoEmRef.current);
      if (resultado.ok) {
        atualizadoEmRef.current = resultado.atualizadoEm;
        setSyncStatus("ok");
      } else if (resultado.conflito) {
        // Outra aba/aparelho salvou depois que carregamos os dados aqui: NÃO sobrescrevemos por cima.
        // A mudança local fica só na tela até a pessoa recarregar e decidir o que fazer — evita apagar dados de outro lugar.
        setSyncStatus("conflito");
      } else {
        setSyncStatus("erro");
      }
    });
    filaSalvamentoRef.current = vez;
    return vez;
  }, [authUser]);

  const tentarSalvarNovamente = useCallback(() => {
    if (ultimoDbRef.current) return persist(ultimoDbRef.current);
  }, [persist]);

  const aparencia = getAparencia(db);
  CAIXA_ALTA = aparencia.maiusculas !== false;
  const t = useMemo(() => buildTheme(theme, aparencia), [theme, aparencia.corFonte, aparencia.corMenu, aparencia.corFonteMenu, aparencia.corDestaque, aparencia.sombra]);
  const zoomUI = [90, 100, 110, 120].includes(Number(aparencia.zoom)) ? Number(aparencia.zoom) / 100 : 1;
  const kRaio = aparencia.raio === "reto" ? 0.25 : aparencia.raio === "redondo" ? 1.6 : 1;
  useEffect(() => { document.documentElement.style.setProperty("--tt-input", CAIXA_ALTA ? "uppercase" : "none"); }, [aparencia.maiusculas]);

  const toggleTheme = async () => {
    const next = theme === "light" ? "dark" : "light";
    setTheme(next);
    await persist({ ...db, tema: next });
  };

  const logAudit = (db2, { usuario, tipoOperacao, entidade, entidadeId, detalhe }) => {
    db2.auditoria = [
      {
        id: uid(), usuario, tipoOperacao, entidade, entidadeId, detalhe: detalhe || "",
        dataCriacao: tipoOperacao === "criação" ? nowISO() : null,
        dataAlteracao: tipoOperacao === "edição" ? nowISO() : null,
        dataExclusao: tipoOperacao === "exclusão" ? nowISO() : null,
        data: nowISO()
      },
      ...db2.auditoria
    ].slice(0, 300);
    return db2;
  };

  const persistComAuditoria = useCallback(async (next, auditEntry) => {
    let d = sincronizarAportesMeta({ ...next });
    if (auditEntry) d = logAudit(d, { usuario: session?.nome, ...auditEntry });
    await persist(d);
  }, [persist, session]);

  const logout = async () => {
    if (SUPABASE_CONFIGURADO) await supabase.auth.signOut();
    setAuthUser(null);
    setSession(null);
    setDb(null);
    atualizadoEmRef.current = null;
    ultimoDbRef.current = null;
    setSyncStatus("ok");
  };

  if (!SUPABASE_CONFIGURADO) {
    return (
      <div style={{ minHeight: 480, display: "flex", alignItems: "center", justifyContent: "center", background: THEME.light.bg, fontFamily: FONT_STACK, padding: 24 }}>
        <div style={{ maxWidth: 420, textAlign: "center", color: THEME.light.text }}>
          <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 8 }}>Conecte o Supabase para continuar</div>
          <p style={{ fontSize: 13.5, color: THEME.light.textMuted, lineHeight: 1.6 }}>
            Configure <code>VITE_SUPABASE_URL</code> e <code>VITE_SUPABASE_ANON_KEY</code> (arquivo <code>.env</code> local, ou nas variáveis de ambiente do Netlify em produção) com os dados do seu projeto Supabase — veja o guia DEPLOY.md.
          </p>
        </div>
      </div>
    );
  }

  if (loading) {
    return (
      <div style={{ minHeight: 480, display: "flex", alignItems: "center", justifyContent: "center", background: THEME.light.bg, fontFamily: FONT_STACK }}>
        <span style={{ color: THEME.light.textMuted }}>Carregando…</span>
      </div>
    );
  }

  if (!session) {
    return (
      <LoginScreen
        t={t} theme={theme} toggleTheme={toggleTheme} db={db}
        onLogin={async (email, senha) => {
          const { data, error } = await supabase.auth.signInWithPassword({ email, password: senha });
          if (error) return "E-mail ou senha inválidos.";
          const { dados, atualizadoEm } = await carregarDadosNuvem(data.user);
          atualizadoEmRef.current = atualizadoEm;
          setAuthUser(data.user);
          setDb(dados);
          setTheme(dados.tema || "light");
          setSession(montarSessao(data.user, dados));
          return null;
        }}
        onCriarConta={async (email, senha) => {
          if (senha.length < 6) return "A senha precisa ter pelo menos 6 caracteres.";
          const { data, error } = await supabase.auth.signUp({ email, password: senha });
          if (error) return error.message.includes("already registered") ? "Esse e-mail já tem uma conta — faça login." : "Não foi possível criar a conta agora.";
          if (!data.session) return "Conta criada! Verifique seu e-mail para confirmar o acesso antes de entrar.";
          const { dados, atualizadoEm } = await carregarDadosNuvem(data.user);
          atualizadoEmRef.current = atualizadoEm;
          setAuthUser(data.user);
          setDb(dados);
          setTheme(dados.tema || "light");
          setSession(montarSessao(data.user, dados));
          return null;
        }}
        onRecuperarSenha={async (email) => {
          const { error } = await supabase.auth.resetPasswordForEmail(email);
          if (error) return "Não foi possível enviar agora. Confira o e-mail informado.";
          return null;
        }}
      />
    );
  }

  return (
    <div style={{ fontFamily: FONTES_UI[aparencia.fonte] || FONT_STACK, background: t.bg, color: t.text, height: zoomUI === 1 ? "100vh" : `calc(100vh / ${zoomUI})`, zoom: zoomUI === 1 ? undefined : zoomUI, display: "flex", position: "relative", transition: "background .2s,color .2s", overflow: "hidden" }}>
      {kRaio !== 1 && <style>{[14, 12, 11].map((r) => `[style*="border-radius: ${r}px"]{border-radius:${Math.round(r * kRaio)}px !important}`).join("")}</style>}
      <style>{`
        html, body { margin: 0; padding: 0; height: 100%; overflow: hidden; }
        * { box-sizing: border-box; }
        ::selection { background: ${t.primary}33; }
        .mono { font-family: ui-monospace, 'SF Mono', 'Cascadia Code', Consolas, monospace; font-variant-numeric: tabular-nums; }
        .display { font-weight: 700; }
        button { font-family: inherit; cursor: pointer; }
        input { font-family: inherit; }
        .scrollbar::-webkit-scrollbar { width: 8px; height: 8px; }
        .scrollbar::-webkit-scrollbar-thumb { background: ${t.border}; border-radius: 8px; }
        @keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }
        .spin { animation: spin 0.8s linear infinite; }
        @media (max-width: 820px) {
          .sidebar-desktop { display: none !important; }
        }
        @media (min-width: 821px) {
          .sidebar-mobile-overlay { display: none !important; }
        }
        @media (max-width: 720px) {
          .grid-2col, .grid-2col-b, .grid-2col-c { grid-template-columns: 1fr !important; }
          .main-content { padding: 14px !important; }
          .cards-row { grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)) !important; }
        }
        @media (max-width: 480px) {
          .modal-shell { max-width: 100% !important; }
        }
        .os-item-row { display: grid; grid-template-columns: minmax(0,1.3fr) minmax(0,1.6fr) 58px 112px 104px 34px; gap: 8px; align-items: center; padding: 8px 10px; }
        @media (max-width: 640px) {
          .os-grid-cab, .os-grid-pg, .os-grid-pg2 { grid-template-columns: 1fr 1fr !important; }
          .os-grid-cab > :first-child, .os-grid-pg > :first-child { grid-column: 1 / -1; }
          .os-item-head { display: none !important; }
          .os-item-row { grid-template-columns: 1fr 1fr; row-gap: 6px; position: relative; padding: 10px 10px 10px; }
          .os-item-row .os-cell[data-label="Item"], .os-item-row .os-cell[data-label="Descrição"] { grid-column: 1 / -1; }
          .os-item-row .os-cell[data-label]::before { content: attr(data-label); display: block; font-size: 10px; font-weight: 700; text-transform: uppercase; opacity: .6; margin-bottom: 3px; }
          .os-item-row .os-cell[data-label="Total"] { text-align: left !important; }
          .os-item-row .os-cell-acao { position: absolute; top: 8px; right: 10px; }
          .os-item-row .os-cell[data-label="Item"] { padding-right: 36px; }
          .os-filtros input[type=date] { flex: 1 1 120px; width: auto !important; }
        }
        @media print {
          .no-print { display: none !important; }
          .sidebar-desktop, .sidebar-mobile-overlay, header { display: none !important; }
          .main-content { padding: 0 !important; max-width: 100% !important; overflow: visible !important; }
          body, html { background: #fff !important; }
          .print-area { display: block !important; color: #000 !important; }
          .print-area table { width: 100%; border-collapse: collapse; }
          .print-area th, .print-area td { border: 1px solid #ccc; padding: 6px 8px; font-size: 11px; color: #000 !important; }
        }
      `}</style>

      {(syncStatus === "erro" || syncStatus === "conflito") && (
        <div
          className="no-print"
          style={{
            position: "fixed", top: 0, left: 0, right: 0, zIndex: 9999,
            background: t.danger, color: "#fff", fontSize: 13, fontWeight: 600,
            padding: "10px 16px", display: "flex", alignItems: "center", justifyContent: "center",
            gap: 12, flexWrap: "wrap", textAlign: "center"
          }}
        >
          <AlertTriangle size={16} style={{ flexShrink: 0 }} />
          {syncStatus === "conflito" ? (
            <>
              <span>Esta tela ficou desatualizada — os dados foram alterados em outro aparelho ou outra aba. A última mudança feita aqui NÃO foi salva, para não apagar o que está na nuvem.</span>
              <button
                onClick={() => window.location.reload()}
                style={{ background: "#fff", color: t.danger, border: "none", borderRadius: 6, padding: "5px 12px", fontWeight: 700, fontSize: 12.5, cursor: "pointer" }}
              >
                Recarregar agora
              </button>
            </>
          ) : (
            <>
              <span>Não foi possível salvar a última alteração na nuvem (falha de conexão). O que você vê na tela ainda não está salvo.</span>
              <button
                onClick={tentarSalvarNovamente}
                style={{ background: "#fff", color: t.danger, border: "none", borderRadius: 6, padding: "5px 12px", fontWeight: 700, fontSize: 12.5, cursor: "pointer" }}
              >
                Tentar salvar de novo
              </button>
            </>
          )}
        </div>
      )}

      <Sidebar
        t={t} route={route} setRoute={setRoute}
        sidebarOpen={sidebarOpen} setSidebarOpen={setSidebarOpen}
        mobileOpen={mobileOpen} setMobileOpen={setMobileOpen}
        session={session}
      />

      <div style={{ flex: 1, minWidth: 0, display: "flex", flexDirection: "column", height: "100%", overflow: "hidden", paddingTop: (syncStatus === "erro" || syncStatus === "conflito") ? 40 : 0, transition: "padding-top .15s" }}>
        <Header
          t={t} theme={theme} toggleTheme={toggleTheme} session={session}
          onLogout={logout}
          onMenu={() => setMobileOpen(true)}
          routeTitle={ROUTE_TITLES[route]}
        />
        <main className="scrollbar main-content" style={{ flex: 1, minHeight: 0, overflowY: "auto", scrollbarGutter: "stable both-edges", padding: "24px", maxWidth: "none", width: "100%", margin: "0" }}>
          {route === "dashboard" && (
            <Dashboard
              t={t} db={db}
              onChange={persistComAuditoria}
              onNovaTransacao={(tipo) => { setIntentTransacao(tipo); setRoute("transacoes"); }}
              onVerTransacoes={() => setRoute("transacoes")}
              onVerMetas={() => setRoute("metas")}
              onVerVeiculo={(id) => { setVeiculoFocoId(id); setRoute("veiculos"); }}
            />
          )}
          {route === "contas" && (
            <ContasView
              t={t} db={db}
              onChange={persistComAuditoria}
            />
          )}
          {route === "cartoes" && (
            <CartoesView
              t={t} db={db}
              onChange={persistComAuditoria}
            />
          )}
          {route === "transacoes" && (
            <TransacoesView
              t={t} db={db}
              intent={intentTransacao}
              onConsumeIntent={() => setIntentTransacao(null)}
              onChange={persistComAuditoria}
            />
          )}
          {route === "planejamento" && (
            <PlanejamentoView
              t={t} db={db}
              onChange={persistComAuditoria}
            />
          )}
          {route === "compras" && (
            <ComprasView t={t} db={db} onChange={persistComAuditoria} />
          )}
          {route === "metas" && (
            <MetasView
              t={t} db={db}
              onChange={persistComAuditoria}
            />
          )}
          {route === "investimentos" && (
            <InvestimentosView
              t={t} db={db}
              onChange={persistComAuditoria}
            />
          )}
          {route === "relatorios" && <RelatoriosView t={t} db={db} />}
          {route === "analista" && (
            <AnalistaFinanceiroView
              t={t} db={db}
              onVerTransacoes={() => setRoute("transacoes")}
              onVerRelatorios={() => setRoute("relatorios")}
            />
          )}
          {route === "categorias" && (
            <CategoriasView
              t={t} db={db}
              onChange={persistComAuditoria}
            />
          )}
          {route === "veiculos" && (
            <VeiculosView
              t={t} db={db}
              onChange={persistComAuditoria}
              veiculoInicialId={veiculoFocoId}
            />
          )}
          {route === "auditoria" && <AuditoriaView t={t} db={db} />}
          {route === "config" && (
            <ConfigView
              t={t} session={session} theme={theme} toggleTheme={toggleTheme} db={db}
              onChange={persistComAuditoria}
            />
          )}
        </main>
      </div>
    </div>
  );
}
