import React, { useState, useEffect, useMemo, useCallback } from "react";
import {
  Calendar, Users, FileCheck, ChevronRight, ChevronDown, Plus, X,
  Clock, CheckCircle2, Circle, AlertCircle, Send, PenLine, Building2,
  ArrowLeft, Loader2, Lock, History, KeyRound, ShieldCheck, Upload, FileWarning
} from "lucide-react";
import * as XLSX from "xlsx";
import { storage } from "./storage";

// ---------------------------------------------------------------------------
// Constantes de domínio
// ---------------------------------------------------------------------------
const DIAS = [
  { key: "seg", label: "2ª feira" },
  { key: "ter", label: "3ª feira" },
  { key: "qua", label: "4ª feira" },
  { key: "qui", label: "5ª feira" },
  { key: "sex", label: "6ª feira" },
  { key: "sab", label: "Sábado" },
];

const STATUS = {
  rascunho: { label: "Rascunho", color: "text-stone-500", bg: "bg-stone-100", icon: Circle },
  em_revisao: { label: "Em revisão (DP)", color: "text-sky-700", bg: "bg-sky-100", icon: AlertCircle },
  aguardando: { label: "Aguardando assinatura", color: "text-amber-700", bg: "bg-amber-100", icon: AlertCircle },
  assinado: { label: "Assinado", color: "text-emerald-700", bg: "bg-emerald-100", icon: CheckCircle2 },
};
const statusLabel = (v) => STATUS[v]?.label || v;

const TIPOS_GESTOR = {
  pedagogico: { label: "Pedagógico", color: "text-violet-700", bg: "bg-violet-100" },
  administrativo: { label: "Administrativo", color: "text-cyan-700", bg: "bg-cyan-100" },
};

// Segmentos usados só dentro do calendário Pedagógico, para marcar quais eventos
// valem para qual etapa de ensino. Evento sem segmento marcado = vale para todos.
const SEGMENTOS = {
  infantil: "Educação Infantil",
  f1: "Ens. Fundamental 1",
  f2: "Ens. Fundamental 2",
  f3: "Ens. Fundamental 3",
  medio: "Ensino Médio",
};

const CHECKLIST_PADRAO = [
  { id: "chk1", label: "Calendários do ciclo cadastrados (eventos, pontes e recesso)", done: true },
  { id: "chk2", label: "Gestores cadastrados com login, senha e calendário vinculado", done: true },
  { id: "chk3", label: "Prazo de preenchimento definido em cada calendário", done: false },
  { id: "chk4", label: "Gestores notificados do início do ciclo", done: false },
  { id: "chk5", label: "Todos os colaboradores preenchidos e em revisão/assinatura", done: false },
  { id: "chk6", label: "Todos os acordos assinados e arquivados", done: false },
];

// Metadados do ciclo anual — únicos, valem para todos os calendários.
const SEED_CICLO_META = {
  ano: 2026,
  statusCiclo: "aberto",
  checklist: CHECKLIST_PADRAO,
};

// Calendários: o RH pode ter quantos precisar (não só 2) e vincular cada gestor a um deles.
// Pedagógico e Administrativo aqui são só os dois de exemplo já pedidos.
const DEFAULT_CALENDARIOS = [
  {
    id: "cal_ped",
    nome: "Calendário Pedagógico",
    tipo: "pedagogico",
    prazoPreenchimento: "2026-02-15",
    eventos: [
      { id: "e1", data: "2026-02-28", label: "Día de Integración Comunidad Cervantina" },
      { id: "e2", data: "2026-03-28", label: "Puertas Abiertas" },
      { id: "e3", data: "2026-05-16", label: "Feria del Libro" },
      { id: "e4", data: "2026-06-13", label: "Fiesta de San Juan" },
      { id: "e5", data: null, mes: "Janeiro", label: "Semana pedagógica — janeiro" },
      { id: "e6", data: "2026-01-27", label: "Reunião de pais — início de curso" },
      { id: "e7", data: null, mes: "Abril", label: "Conselho de classe 1º" },
    ],
    pontes: [
      { id: "p1", data: "2026-02-16", label: "PONTE - Carnaval" },
      { id: "p2", data: "2026-02-18", label: "PONTE - Carnaval" },
      { id: "p3", data: "2026-04-02", label: "PONTE - Sexta-Feira Santa" },
      { id: "p4", data: "2026-04-20", label: "PONTE - Tiradentes" },
      { id: "p5", data: "2026-06-05", label: "PONTE - Corpus Christi" },
    ],
    recesso: [
      { id: "r1", data: "2026-01-16", label: "Recesso escolar" },
      { id: "r2", data: "2026-01-19", label: "Recesso escolar" },
      { id: "r3", data: "2026-01-20", label: "Recesso escolar" },
      { id: "r4", data: "2026-01-21", label: "Recesso escolar" },
      { id: "r5", data: "2026-01-22", label: "Recesso escolar" },
      { id: "r6", data: "2026-01-23", label: "Recesso escolar" },
    ],
  },
  {
    id: "cal_adm",
    nome: "Calendário Administrativo",
    tipo: "administrativo",
    prazoPreenchimento: "2026-02-15",
    eventos: [
      { id: "ea1", data: "2026-02-28", label: "Día de Integración Comunidad Cervantina" },
      { id: "ea2", data: "2026-03-28", label: "Puertas Abiertas — apoio administrativo" },
      { id: "ea3", data: null, mes: "Janeiro", label: "Fechamento financeiro do ano anterior" },
      { id: "ea4", data: null, mes: "Julho", label: "Reunião de equipe administrativa — meio do ano" },
    ],
    pontes: [
      { id: "pa1", data: "2026-02-16", label: "PONTE - Carnaval" },
      { id: "pa2", data: "2026-02-18", label: "PONTE - Carnaval" },
      { id: "pa3", data: "2026-04-02", label: "PONTE - Sexta-Feira Santa" },
      { id: "pa4", data: "2026-04-20", label: "PONTE - Tiradentes" },
      { id: "pa5", data: "2026-06-05", label: "PONTE - Corpus Christi" },
    ],
    recesso: [
      { id: "ra1", data: "2026-01-02", label: "Recesso administrativo" },
      { id: "ra2", data: "2026-01-05", label: "Recesso administrativo" },
      { id: "ra3", data: "2026-01-06", label: "Recesso administrativo" },
    ],
  },
];

// Gestores: cadastro inicial. Em produção o RH cadastraria pela tela "Gestores" (login = e-mail
// corporativo Microsoft 365, sem necessidade de senha própria). Aqui simulamos login+senha próprios.
const DEFAULT_GESTORES = [
  { id: "g1", nome: "Daniela Galhera", login: "daniela.galhera", senha: "trocar123", tipo: "pedagogico", calendarioId: "cal_ped" },
  { id: "g2", nome: "Marcos Lima", login: "marcos.lima", senha: "trocar123", tipo: "administrativo", calendarioId: "cal_adm" },
];

// Papéis de diretoria: geral assina tudo; administrativo/pedagógico assinam só a vertente deles.
const PAPEL_DIRETOR = {
  geral: "Diretor(a) Geral",
  administrativo: "Diretor(a) Administrativo(a)",
  pedagogico: "Diretor(a) Pedagógico(a)",
};

const DEFAULT_DIRETORES = [
  { id: "d1", nome: "Diretor(a) Geral", login: "diretor.geral", senha: "trocar123", papel: "geral" },
  { id: "d2", nome: "Diretora Administrativa", login: "diretora.administrativa", senha: "trocar123", papel: "administrativo" },
  { id: "d3", nome: "Diretor Pedagógico", login: "diretor.pedagogico", senha: "trocar123", papel: "pedagogico" },
];

// Contas fixas (só RH) — também simulação. Em produção seriam permissões dentro do SSO.
const CONTA_RH = { login: "rh", senha: "RH2026" };

// Dado o tipo de calendário (administrativo/pedagógico), retorna os 2 diretores que devem assinar:
// o geral (sempre) e o responsável pela vertente específica.
function diretoresResponsaveis(tipo, diretores) {
  const geral = diretores.find((d) => d.papel === "geral");
  const especifico = diretores.find((d) => d.papel === tipo);
  return { geral, especifico };
}

// Resolve o calendário efetivo de um colaborador a partir do gestor dele.
function calendarioDoColaborador(colaborador, gestores, calendarios, cicloMeta) {
  const gestor = gestores.find((g) => g.id === colaborador.gestorId);
  const cal = calendarios.find((c) => c.id === gestor?.calendarioId) || calendarios[0];
  return { ...cal, ano: cicloMeta.ano, statusCiclo: cicloMeta.statusCiclo };
}

const emptySchedule = () =>
  Object.fromEntries(DIAS.map((d) => [d.key, { e1: "", s1: "", e2: "", s2: "", desconto: "" }]));

const SEED_COLABORADORES = [
  {
    id: "c1",
    gestorId: "g1",
    re: "1888",
    nome: "Fernanda Garcia",
    cargo: "Professora",
    orientadora: "Daniela Galhera",
    status: "rascunho",
    eventHours: { e1: "6:00", e3: "0:00", e4: "3:00", e5: "2:00", e6: "2:30", e7: "4:00" },
    horarioAtual: {
      seg: { e1: "08:00", s1: "12:10", e2: "13:50", s2: "15:30", desconto: "" },
      ter: { e1: "13:50", s1: "18:40", e2: "", s2: "", desconto: "" },
      qua: { e1: "08:00", s1: "13:00", e2: "", s2: "", desconto: "" },
      qui: { e1: "08:00", s1: "11:20", e2: "13:00", s2: "16:10", desconto: "" },
      sex: { e1: "08:00", s1: "12:10", e2: "13:50", s2: "15:30", desconto: "" },
      sab: { e1: "", s1: "", e2: "", s2: "", desconto: "" },
    },
    horarioAnoAnterior: {
      seg: { e1: "", s1: "", e2: "", s2: "", desconto: "", total: "5:40" },
      ter: { e1: "", s1: "", e2: "", s2: "", desconto: "", total: "4:50" },
      qua: { e1: "", s1: "", e2: "", s2: "", desconto: "", total: "3:20" },
      qui: { e1: "", s1: "", e2: "", s2: "", desconto: "", total: "4:10" },
      sex: { e1: "", s1: "", e2: "", s2: "", desconto: "", total: "4:10" },
      sab: { e1: "", s1: "", e2: "", s2: "", desconto: "", total: "0:00" },
    },
  },
  {
    id: "c2",
    gestorId: "g1",
    re: "1999",
    nome: "Vitoria Oliveira Santos",
    cargo: "Professora",
    orientadora: "Daniela Galhera",
    status: "aguardando",
    eventHours: { e1: "0:00", e3: "4:00", e4: "3:00", e5: "3:00", e6: "4:00", e7: "4:00" },
    horarioAtual: {
      seg: { e1: "07:30", s1: "12:00", e2: "13:00", s2: "16:40", desconto: "" },
      ter: { e1: "07:40", s1: "12:00", e2: "13:00", s2: "18:30", desconto: "" },
      qua: { e1: "07:30", s1: "12:00", e2: "13:00", s2: "17:00", desconto: "" },
      qui: { e1: "07:30", s1: "12:00", e2: "13:00", s2: "16:40", desconto: "" },
      sex: { e1: "07:30", s1: "12:00", e2: "12:30", s2: "13:20", desconto: "" },
      sab: { e1: "", s1: "", e2: "", s2: "", desconto: "" },
    },
    horarioAnoAnterior: emptySchedule(),
  },
  {
    id: "c3",
    gestorId: "g2",
    re: "2041",
    nome: "Marcos Andrade",
    cargo: "Assistente Administrativo",
    orientadora: "Marcos Lima",
    status: "assinado",
    eventHours: { e1: "3:00", e3: "0:00", e4: "0:00", e5: "2:00", e6: "2:30", e7: "4:00" },
    horarioAtual: {
      seg: { e1: "07:30", s1: "12:00", e2: "13:00", s2: "16:00", desconto: "" },
      ter: { e1: "07:30", s1: "12:00", e2: "13:00", s2: "16:00", desconto: "" },
      qua: { e1: "07:30", s1: "12:00", e2: "13:00", s2: "16:00", desconto: "" },
      qui: { e1: "07:30", s1: "12:00", e2: "13:00", s2: "16:00", desconto: "" },
      sex: { e1: "07:30", s1: "12:00", e2: "", s2: "", desconto: "" },
      sab: { e1: "", s1: "", e2: "", s2: "", desconto: "" },
    },
    horarioAnoAnterior: emptySchedule(),
  },
];

// ---------------------------------------------------------------------------
// Helpers de tempo
// ---------------------------------------------------------------------------
function toMinutes(hhmm) {
  if (!hhmm || typeof hhmm !== "string" || !hhmm.includes(":")) return 0;
  const [h, m] = hhmm.split(":").map(Number);
  if (Number.isNaN(h) || Number.isNaN(m)) return 0;
  return h * 60 + m;
}
function minutesToHHMM(total) {
  const sign = total < 0 ? "-" : "";
  const abs = Math.abs(Math.round(total));
  const h = Math.floor(abs / 60);
  const m = abs % 60;
  return `${sign}${h}:${String(m).padStart(2, "0")}`;
}
function dayTotalMinutes(day) {
  if (!day) return 0;
  const bloco1 = Math.max(toMinutes(day.s1) - toMinutes(day.e1), 0);
  const bloco2 = Math.max(toMinutes(day.s2) - toMinutes(day.e2), 0);
  const desconto = toMinutes(day.desconto);
  return Math.max(bloco1 + bloco2 - desconto, 0);
}
function weekdayKeyFromISO(iso) {
  // 0=domingo..6=sabado -> map to our keys, treating domingo as sab-fallback (não usado)
  const d = new Date(iso + "T00:00:00");
  const idx = d.getDay(); // 0 dom, 1 seg ... 6 sab
  const map = { 1: "seg", 2: "ter", 3: "qua", 4: "qui", 5: "sex", 6: "sab", 0: "sab" };
  return map[idx];
}
function fmtDate(iso) {
  if (!iso) return "—";
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
}
function fmtDateTime(isoDateTime) {
  const d = new Date(isoDateTime);
  return d.toLocaleString("pt-BR", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" });
}

// ---------------------------------------------------------------------------
// Helpers de importação da planilha de cadastro (RH)
// ---------------------------------------------------------------------------
function normStr(s) {
  return String(s || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
}
function normDia(s) {
  const t = normStr(s);
  if (t.startsWith("seg")) return "seg";
  if (t.startsWith("ter")) return "ter";
  if (t.startsWith("qua")) return "qua";
  if (t.startsWith("qui")) return "qui";
  if (t.startsWith("sex")) return "sex";
  if (t.startsWith("sab")) return "sab";
  return null;
}
function excelTimeToHHMM(val) {
  if (val === null || val === undefined || val === "") return "";
  if (typeof val === "number") {
    const totalMin = Math.round(val * 24 * 60);
    const h = Math.floor(totalMin / 60) % 24;
    const m = totalMin % 60;
    return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}`;
  }
  if (val instanceof Date) {
    return `${String(val.getHours()).padStart(2, "0")}:${String(val.getMinutes()).padStart(2, "0")}`;
  }
  const m = String(val).trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? `${m[1].padStart(2, "0")}:${m[2]}` : "";
}
function acharColuna(headers, teste) {
  return headers.find((h) => teste(normStr(h)));
}
function normalizeTipoTexto(v) {
  const t = normStr(v);
  if (t.includes("pedagog")) return "pedagogico";
  if (t.includes("administrat")) return "administrativo";
  return null;
}
function normalizeSegmentoTexto(v) {
  const t = normStr(v);
  if (!t) return "";
  if (t.includes("infantil")) return "infantil";
  if (t.includes("medio")) return "medio";
  const m = t.match(/fundamental\s*([123])/);
  if (m) return "f" + m[1];
  return "";
}

// Lê um arquivo .xlsx de cadastro (uma linha por dia da semana por colaborador) e retorna
// um array de colaboradores agrupados, prontos para revisão antes de importar.
async function parsePlanilhaColaboradores(file, gestores) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const linhas = XLSX.utils.sheet_to_json(ws, { defval: "", raw: true });
  if (linhas.length === 0) return { grupos: [], erro: "A planilha está vazia." };

  const headers = Object.keys(linhas[0]);
  const colRe = acharColuna(headers, (h) => h === "re");
  const colNome = acharColuna(headers, (h) => h.includes("nome"));
  const colCargo = acharColuna(headers, (h) => h.includes("cargo"));
  const colGestor = acharColuna(headers, (h) => h.includes("gestor") || h.includes("orientador"));
  const colCalendario = acharColuna(headers, (h) => h.includes("calendario"));
  const colSegmento = acharColuna(headers, (h) => h.includes("segmento"));
  const colDia = acharColuna(headers, (h) => h.includes("dia"));
  const colEntrada = acharColuna(headers, (h) => h.includes("entrada") && !h.includes("retorno"));
  const colSaidaAlmoco = acharColuna(headers, (h) => h.includes("saida") && h.includes("almoco"));
  const colRetorno = acharColuna(headers, (h) => h.includes("retorno"));
  const colSaidaFinal = acharColuna(headers, (h) => h.includes("saida") && !h.includes("almoco"));

  if (!colRe || !colNome || !colDia) {
    return { grupos: [], erro: "Não encontrei as colunas RE, NOME e dia da semana na planilha. Confira se o cabeçalho está na primeira linha." };
  }

  const grupos = new Map();
  for (const linha of linhas) {
    const re = String(linha[colRe] ?? "").trim();
    if (!re) continue;
    const diaKey = normDia(linha[colDia]);
    if (!diaKey) continue;

    if (!grupos.has(re)) {
      const gestorTexto = String(linha[colGestor] ?? "").trim();
      const gestorMatch = gestores.find((g) => normStr(g.nome) === normStr(gestorTexto));
      const tipoTexto = colCalendario ? String(linha[colCalendario] ?? "").trim() : "";
      const segmentoTexto = colSegmento ? String(linha[colSegmento] ?? "").trim() : "";
      grupos.set(re, {
        re,
        nome: String(linha[colNome] ?? "").trim(),
        cargo: colCargo ? String(linha[colCargo] ?? "").trim() : "",
        gestorTexto,
        gestorId: gestorMatch ? gestorMatch.id : null,
        tipoTexto,
        tipoPlanilha: normalizeTipoTexto(tipoTexto),
        segmentoTexto,
        segmento: normalizeSegmentoTexto(segmentoTexto),
        horarioAtual: emptySchedule(),
        diasPreenchidos: [],
      });
    }
    const grupo = grupos.get(re);
    grupo.horarioAtual[diaKey] = {
      e1: colEntrada ? excelTimeToHHMM(linha[colEntrada]) : "",
      s1: colSaidaAlmoco ? excelTimeToHHMM(linha[colSaidaAlmoco]) : "",
      e2: colRetorno ? excelTimeToHHMM(linha[colRetorno]) : "",
      s2: colSaidaFinal ? excelTimeToHHMM(linha[colSaidaFinal]) : "",
      desconto: "",
    };
    grupo.diasPreenchidos.push(diaKey);
  }

  return { grupos: Array.from(grupos.values()), erro: null };
}

// Lê um arquivo .xlsx com linhas de calendário: Data, Descrição, Tipo (Evento/Ponte/Recesso)
// e, opcionalmente, Segmento (só usado se Tipo = Evento, em calendários Pedagógicos).
async function parsePlanilhaCalendario(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const linhas = XLSX.utils.sheet_to_json(ws, { defval: "", raw: true });
  if (linhas.length === 0) return { linhas: [], erro: "A planilha está vazia." };

  const headers = Object.keys(linhas[0]);
  const colData = acharColuna(headers, (h) => h.includes("data"));
  const colDescricao = acharColuna(headers, (h) => h.includes("descri") || h.includes("atividade") || h.includes("evento"));
  const colTipo = acharColuna(headers, (h) => h === "tipo");
  const colSegmento = acharColuna(headers, (h) => h.includes("segmento"));

  if (!colData || !colDescricao || !colTipo) {
    return { linhas: [], erro: "Não encontrei as colunas Data, Descrição e Tipo na planilha. Confira se o cabeçalho está na primeira linha." };
  }

  const normalizeTipoLinha = (v) => {
    const t = normStr(v);
    if (t.includes("ponte")) return "pontes";
    if (t.includes("recesso")) return "recesso";
    return "eventos";
  };

  const resultado = [];
  for (const linha of linhas) {
    const descricao = String(linha[colDescricao] ?? "").trim();
    if (!descricao) continue;
    const dataCell = linha[colData];
    let iso = "";
    if (typeof dataCell === "number") {
      const dt = XLSX.SSF.parse_date_code(dataCell);
      if (dt) iso = `${dt.y}-${String(dt.m).padStart(2, "0")}-${String(dt.d).padStart(2, "0")}`;
    } else {
      iso = brParaIso(String(dataCell)) || "";
    }
    const tipoLista = normalizeTipoLinha(linha[colTipo]);
    const segmentoTexto = colSegmento ? String(linha[colSegmento] ?? "").trim() : "";
    resultado.push({
      id: `${tipoLista[0]}${Date.now()}_${resultado.length}`,
      data: iso,
      label: descricao,
      lista: tipoLista,
      segmentoTexto,
      segmento: normalizeSegmentoTexto(segmentoTexto),
    });
  }
  return { linhas: resultado, erro: null };
}

// ---------------------------------------------------------------------------
// Diff entre duas versões de um colaborador -> lista de alterações para o histórico
// ---------------------------------------------------------------------------
const CAMPO_LABEL = { e1: "Entrada 1", s1: "Saída 1", e2: "Entrada 2", s2: "Saída 2", desconto: "Desconto" };

function diffColaborador(antigo, novo) {
  const changes = [];
  const disp = (v) => (v === undefined || v === null || v === "" ? "—" : String(v));

  ["re", "nome", "cargo", "orientadora", "status", "motivoDevolucao"].forEach((k) => {
    if ((antigo?.[k] || "") !== (novo?.[k] || "")) {
      if (k === "motivoDevolucao" && !novo?.[k]) return; // só loga quando um motivo foi de fato escrito
      const labels = { status: "Status", re: "R.E.", nome: "Nome", cargo: "Cargo", motivoDevolucao: "Motivo da devolução", orientadora: "Orientador(a)" };
      const de = k === "status" ? statusLabel(antigo?.[k]) : disp(antigo?.[k]);
      const para = k === "status" ? statusLabel(novo?.[k]) : disp(novo?.[k]);
      changes.push({ campo: labels[k], de, para });
    }
  });

  const evKeys = new Set([...Object.keys(antigo?.eventHours || {}), ...Object.keys(novo?.eventHours || {})]);
  evKeys.forEach((k) => {
    const a = antigo?.eventHours?.[k] || "";
    const b = novo?.eventHours?.[k] || "";
    if (a !== b) changes.push({ campo: `Horas do evento ${k}`, de: disp(a), para: disp(b) });
  });

  [["horarioAtual", "Horário atual"], ["horarioAnoAnterior", "Horário ano anterior"]].forEach(([key, label]) => {
    DIAS.forEach((d) => {
      Object.keys(CAMPO_LABEL).forEach((campo) => {
        const a = antigo?.[key]?.[d.key]?.[campo] || "";
        const b = novo?.[key]?.[d.key]?.[campo] || "";
        if (a !== b) changes.push({ campo: `${label} — ${d.label} — ${CAMPO_LABEL[campo]}`, de: disp(a), para: disp(b) });
      });
    });
  });

  const ovKeys = new Set([...Object.keys(antigo?.overridesCompensar || {}), ...Object.keys(novo?.overridesCompensar || {})]);
  ovKeys.forEach((k) => {
    const a = antigo?.overridesCompensar?.[k] ?? "";
    const b = novo?.overridesCompensar?.[k] ?? "";
    if (a !== b) changes.push({ campo: `Ajuste manual — ponte/recesso ${k}`, de: a || "automático", para: b || "automático" });
  });

  const ASSINANTE_LABEL = { gestor: "Gestor(a)/Orientador(a)", diretoria1: "Diretoria (1)", diretoria2: "Diretoria (2)", colaborador: "Colaborador(a)" };
  Object.keys(ASSINANTE_LABEL).forEach((who) => {
    const a = !!antigo?.assinantes?.[who];
    const b = !!novo?.assinantes?.[who];
    if (a !== b && b) changes.push({ campo: `Assinatura — ${ASSINANTE_LABEL[who]}`, de: "Pendente", para: "Assinado" });
  });

  return changes;
}

// ---------------------------------------------------------------------------
// Cálculo consolidado de um colaborador
// ---------------------------------------------------------------------------
function useCalculo(colaborador, ciclo) {
  return useMemo(() => {
    if (!colaborador) return null;
    const eventosAplicaveis = ciclo.eventos.filter(
      (ev) => ciclo.tipo !== "pedagogico" || !ev.segmentos || ev.segmentos.length === 0 || ev.segmentos.includes(colaborador.segmento)
    );
    const eventosTotalMin = eventosAplicaveis.reduce((acc, ev) => {
      const h = colaborador.eventHours?.[ev.id];
      return acc + toMinutes(h);
    }, 0);
    const acrescimoMin = eventosTotalMin * 0.5;
    const compensadoMin = eventosTotalMin + acrescimoMin;

    const pontesRows = ciclo.pontes.map((p) => {
      const key = weekdayKeyFromISO(p.data);
      const day = colaborador.horarioAtual?.[key];
      const automatico = dayTotalMinutes(day);
      const override = colaborador.overridesCompensar?.[p.id];
      const temOverride = override !== undefined && override !== "";
      const minutos = temOverride ? toMinutes(override) : automatico;
      return { ...p, dayKey: key, minutos, automatico, temOverride };
    });
    const pontesTotalMin = pontesRows.reduce((a, r) => a + r.minutos, 0);

    // Pedagógico: recesso usa o horário do ano anterior (com desconto próprio).
    // Administrativo: não tem horário do ano anterior nem desconto — recesso usa o horário semanal atual.
    const usaAnoAnteriorNoRecesso = ciclo.tipo !== "administrativo";
    const recessoRows = ciclo.recesso.map((rec) => {
      const key = weekdayKeyFromISO(rec.data);
      let automatico;
      if (usaAnoAnteriorNoRecesso) {
        const dayPrev = colaborador.horarioAnoAnterior?.[key];
        automatico = dayPrev?.total ? toMinutes(dayPrev.total) : dayTotalMinutes(dayPrev);
      } else {
        automatico = dayTotalMinutes(colaborador.horarioAtual?.[key]);
      }
      const override = colaborador.overridesCompensar?.[rec.id];
      const temOverride = override !== undefined && override !== "";
      const minutos = temOverride ? toMinutes(override) : automatico;
      return { ...rec, dayKey: key, minutos, automatico, temOverride };
    });
    const recessoTotalMin = recessoRows.reduce((a, r) => a + r.minutos, 0);

    const aCompensarMin = pontesTotalMin + recessoTotalMin;
    const saldoMin = compensadoMin - aCompensarMin;

    return {
      eventosTotalMin, acrescimoMin, compensadoMin, eventosAplicaveis,
      pontesRows, pontesTotalMin,
      recessoRows, recessoTotalMin,
      aCompensarMin, saldoMin, usaAnoAnteriorNoRecesso,
    };
  }, [colaborador, ciclo]);
}

// ---------------------------------------------------------------------------
// UI atoms
// ---------------------------------------------------------------------------
function StatusPill({ status }) {
  const s = STATUS[status] || STATUS.rascunho;
  const Icon = s.icon;
  return (
    <span className={`inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 text-xs font-medium ${s.bg} ${s.color}`}>
      <Icon size={13} />
      {s.label}
    </span>
  );
}

function TimeInput({ value, onChange, disabled }) {
  return (
    <input
      type="text"
      placeholder="--:--"
      value={value || ""}
      disabled={disabled}
      onChange={(e) => onChange(e.target.value)}
      className="w-20 rounded-md border border-stone-300 bg-white px-2 py-1.5 text-center font-mono text-sm text-stone-800 focus:border-blue-700 focus:outline-none focus:ring-1 focus:ring-blue-700 disabled:bg-stone-50 disabled:text-stone-400"
    />
  );
}

// ---------------------------------------------------------------------------
// Campo de data em texto, formato dd/mm/aaaa (com máscara automática), mais
// rápido de digitar do que o seletor nativo do navegador. Guarda por baixo no
// formato ISO (aaaa-mm-dd), igual o resto do sistema já usa.
// ---------------------------------------------------------------------------
function isoParaBr(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  if (!y || !m || !d) return "";
  return `${d}/${m}/${y}`;
}
function brParaIso(txt) {
  const m = String(txt || "").trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return null;
  const [, d, mo, y] = m;
  const dd = d.padStart(2, "0"), mm = mo.padStart(2, "0");
  if (+dd < 1 || +dd > 31 || +mm < 1 || +mm > 12) return null;
  return `${y}-${mm}-${dd}`;
}
function maskDataDigitada(v) {
  const digitos = v.replace(/\D/g, "").slice(0, 8);
  if (digitos.length > 4) return `${digitos.slice(0, 2)}/${digitos.slice(2, 4)}/${digitos.slice(4)}`;
  if (digitos.length > 2) return `${digitos.slice(0, 2)}/${digitos.slice(2)}`;
  return digitos;
}
function DateTextInput({ value, onChange, disabled, className }) {
  const [texto, setTexto] = useState(isoParaBr(value));
  const [invalido, setInvalido] = useState(false);
  useEffect(() => { setTexto(isoParaBr(value)); setInvalido(false); }, [value]);

  const confirmar = (txt) => {
    if (txt.trim() === "") { setInvalido(false); return; }
    const iso = brParaIso(txt);
    if (iso) { onChange(iso); setInvalido(false); }
    else setInvalido(true);
  };

  return (
    <input
      type="text"
      inputMode="numeric"
      placeholder="dd/mm/aaaa"
      value={texto}
      disabled={disabled}
      onChange={(e) => setTexto(maskDataDigitada(e.target.value))}
      onBlur={(e) => confirmar(e.target.value)}
      onKeyDown={(e) => e.key === "Enter" && confirmar(e.currentTarget.value)}
      className={
        className ||
        `w-28 rounded-md border px-2 py-1 text-xs font-mono disabled:bg-stone-50 ${invalido ? "border-rose-400" : "border-stone-300"}`
      }
    />
  );
}

function SectionCard({ title, icon: Icon, children, right }) {
  return (
    <div className="rounded-xl border border-stone-200 bg-white shadow-sm">
      <div className="flex items-center justify-between border-b border-stone-100 px-5 py-3.5">
        <div className="flex items-center gap-2">
          {Icon && <Icon size={17} className="text-blue-900" />}
          <h3 className="font-serif text-[15px] font-semibold text-stone-800">{title}</h3>
        </div>
        {right}
      </div>
      <div className="p-5">{children}</div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Gera um .html autônomo do acordo, pronto para abrir e imprimir fora do artefato
// (o window.print() de dentro do artefato costuma ser bloqueado pelo sandbox do iframe).
// ---------------------------------------------------------------------------
function gerarHtmlAcordo(colaborador, ciclo, calc, diretores) {
  const { geral, especifico } = diretoresResponsaveis(ciclo.tipo, diretores || []);
  const esc = (s) => String(s ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
  const linhaEventos = calc.eventosAplicaveis.map((ev) => {
    const min = toMinutes(colaborador.eventHours?.[ev.id]);
    return `<tr><td>${esc(ev.data ? fmtDate(ev.data) : ev.mes)}</td><td>${esc(ev.label)}</td><td class="r">${minutesToHHMM(min)}</td><td class="r">${minutesToHHMM(min * 0.5)}</td></tr>`;
  }).join("");
  const linhaHorario = DIAS.map((d) => {
    const day = colaborador.horarioAtual[d.key];
    const min = dayTotalMinutes(day);
    const descontoCol = calc.usaAnoAnteriorNoRecesso ? `<td class="c">${esc(day.desconto || "-")}</td>` : "";
    return `<tr><td>${d.label}</td><td class="c">${esc(day.e1 || "-")}</td><td class="c">${esc(day.s1 || "-")}</td><td class="c">${esc(day.e2 || "-")}</td><td class="c">${esc(day.s2 || "-")}</td>${descontoCol}<td class="r">${minutesToHHMM(min)}</td></tr>`;
  }).join("");
  const linhaPontes = calc.pontesRows.map((r) => `<tr><td>${fmtDate(r.data)}</td><td>${DIAS.find((d) => d.key === r.dayKey)?.label}</td><td>${esc(r.label)}</td><td class="r">${minutesToHHMM(r.minutos)}</td></tr>`).join("");
  const linhaRecesso = calc.recessoRows.map((r) => `<tr><td>${fmtDate(r.data)}</td><td>${DIAS.find((d) => d.key === r.dayKey)?.label}</td><td class="r">${minutesToHHMM(r.minutos)}</td></tr>`).join("");

  return `<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8">
<title>Acordo de Compensação — ${esc(colaborador.nome)}</title>
<style>
  body { font-family: Arial, Helvetica, sans-serif; color: #1c1917; max-width: 800px; margin: 30px auto; padding: 0 20px; font-size: 13px; }
  h1 { font-size: 18px; color: #1e3a5f; margin-bottom: 2px; }
  h2 { font-size: 13px; background: #1e3a5f; color: #fff; padding: 6px 10px; margin: 22px 0 0; }
  .sub { color: #6b7280; margin-bottom: 18px; font-size: 12px; }
  table { width: 100%; border-collapse: collapse; margin-bottom: 4px; }
  th, td { border: 1px solid #e5e7eb; padding: 5px 8px; text-align: left; font-size: 12px; }
  th { background: #f3f4f6; }
  .r { text-align: right; font-family: monospace; }
  .c { text-align: center; font-family: monospace; }
  .saldo { margin-top: 16px; font-size: 14px; font-weight: bold; }
  .assinaturas { margin-top: 50px; display: flex; flex-wrap: wrap; gap: 40px 60px; }
  .assinatura { width: 260px; text-align: center; }
  .linha { border-top: 1px solid #1c1917; padding-top: 4px; margin-top: 40px; }
  .cargo { color: #6b7280; font-size: 11px; }
  .controles { position: sticky; top: 0; background: #fff; padding: 10px 0; margin-bottom: 10px; border-bottom: 1px solid #e5e7eb; }
  .controles button { background: #1e3a5f; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; font-size: 13px; cursor: pointer; }
  @media print { body { margin: 0; } .controles { display: none; } }
</style></head>
<body>
  <div class="controles"><button onclick="window.print()">Imprimir / Salvar como PDF</button></div>
  <h1>Acordo de Compensação de Horas</h1>
  <p class="sub">${esc(colaborador.nome)} · R.E. ${esc(colaborador.re)} · ${esc(colaborador.cargo || "Cargo não informado")} · Orientador(a)/Gestor(a): ${esc(colaborador.orientadora)}${ciclo.tipo === "pedagogico" && colaborador.segmento ? " · " + esc(SEGMENTOS[colaborador.segmento] || colaborador.segmento) : ""} · Ciclo ${ciclo.ano} · ${esc(ciclo.nome)}</p>

  <h2>Período de compensação (eventos)</h2>
  <table><thead><tr><th>Data</th><th>Atividade</th><th class="r">Hs trabalhadas</th><th class="r">+50%</th></tr></thead>
  <tbody>${linhaEventos}</tbody>
  <tfoot><tr><td colspan="2"><b>Total compensado (com acréscimo)</b></td><td colspan="2" class="r"><b>${minutesToHHMM(calc.compensadoMin)}</b></td></tr></tfoot></table>

  <h2>Horário semanal — ano vigente</h2>
  <table><thead><tr><th>Dia</th><th class="c">Entrada 1</th><th class="c">Saída 1</th><th class="c">Entrada 2</th><th class="c">Saída 2</th>${calc.usaAnoAnteriorNoRecesso ? '<th class="c">Desconto</th>' : ""}<th class="r">Total</th></tr></thead>
  <tbody>${linhaHorario}</tbody></table>

  <h2>Pontes e feriados a compensar</h2>
  <table><thead><tr><th>Data</th><th>Dia</th><th>Evento</th><th class="r">Horas</th></tr></thead>
  <tbody>${linhaPontes}</tbody></table>

  <h2>Recesso escolar a compensar</h2>
  <table><thead><tr><th>Data</th><th>Dia</th><th class="r">Horas</th></tr></thead>
  <tbody>${linhaRecesso}</tbody>
  <tfoot><tr><td colspan="2"><b>Total a compensar (pontes + recesso)</b></td><td class="r"><b>${minutesToHHMM(calc.aCompensarMin)}</b></td></tr></tfoot></table>

  <p class="saldo">Saldo do ciclo: ${minutesToHHMM(calc.saldoMin)}</p>

  <p style="margin-top:40px; text-align:right;">São Paulo, _____ de _______________ de ${ciclo.ano}.</p>
  <div class="assinaturas">
    <div class="assinatura"><p class="linha">${esc(colaborador.orientadora || "Gestor(a)/Orientador(a)")}</p><p class="cargo">Gestor(a) / Orientador(a)</p></div>
    <div class="assinatura"><p class="linha">&nbsp;</p><p class="cargo">${esc(geral?.nome || "Diretor(a) Geral")}</p></div>
    <div class="assinatura"><p class="linha">&nbsp;</p><p class="cargo">${esc(especifico?.nome || PAPEL_DIRETOR[ciclo.tipo] || "")}</p></div>
    <div class="assinatura"><p class="linha">${esc(colaborador.nome)}</p><p class="cargo">Colaborador(a) — R.E. ${esc(colaborador.re)}</p></div>
  </div>
</body></html>`;
}

// ---------------------------------------------------------------------------
// Tela: detalhe do colaborador (preenchido pelo gestor)
// ---------------------------------------------------------------------------
function ColaboradorDetalhe({ colaborador, ciclo, onUpdate, onVoltar, onMudarStatus, readOnly, historico, podeAgirRH, diretores, session, onExcluir }) {
  const calc = useCalculo(colaborador, ciclo);
  if (!colaborador || !calc) return null;
  const travado = readOnly || colaborador.status === "assinado" || ciclo.statusCiclo === "encerrado";
  const podeExcluir = podeAgirRH || (session?.tipo === "gestor" && session.id === colaborador.gestorId && colaborador.status === "rascunho");

  const setHorario = (tipo, diaKey, campo, valor) => {
    onUpdate({
      ...colaborador,
      [tipo]: {
        ...colaborador[tipo],
        [diaKey]: { ...colaborador[tipo][diaKey], [campo]: valor },
      },
    });
  };
  const setEventHour = (eventId, valor) => {
    onUpdate({ ...colaborador, eventHours: { ...colaborador.eventHours, [eventId]: valor } });
  };
  const setOverrideCompensar = (id, valor) => {
    onUpdate({ ...colaborador, overridesCompensar: { ...colaborador.overridesCompensar, [id]: valor } });
  };

  return (
    <div className="space-y-5">
      <style>{`
        @media print {
          .no-print { display: none !important; }
          .print-only { display: block !important; }
          body { background: white; }
        }
        .print-only { display: none; }
      `}</style>

      <div className="flex items-center justify-between no-print">
        <button onClick={onVoltar} className="flex items-center gap-1.5 text-sm font-medium text-stone-500 hover:text-stone-800">
          <ArrowLeft size={16} /> Voltar
        </button>
        <div className="flex items-center gap-3">
          <button
            onClick={() => {
              const html = gerarHtmlAcordo(colaborador, ciclo, calc, diretores);
              const blob = new Blob([html], { type: "text/html" });
              const url = URL.createObjectURL(blob);
              const nomeArquivo = `acordo_${(colaborador.re || "sem-re")}_${(colaborador.nome || "colaborador").replace(/\s+/g, "_")}.html`;
              const novaAba = window.open(url, "_blank");
              if (!novaAba) {
                const a = document.createElement("a");
                a.href = url;
                a.download = nomeArquivo;
                document.body.appendChild(a);
                a.click();
                a.remove();
              }
              setTimeout(() => URL.revokeObjectURL(url), 30000);
            }}
            className="flex items-center gap-1.5 rounded-lg border border-stone-300 bg-white px-3 py-1.5 text-sm font-medium text-stone-700 hover:bg-stone-50"
          >
            <FileCheck size={15} /> Gerar acordo para impressão
          </button>
          <StatusPill status={colaborador.status} />
          {podeExcluir && (
            <button
              onClick={() => {
                if (window.confirm(`Excluir o cadastro de ${colaborador.nome}? Essa ação não pode ser desfeita.`)) {
                  onExcluir(colaborador.id, colaborador.nome);
                }
              }}
              className="flex items-center gap-1.5 rounded-lg border border-rose-200 bg-white px-3 py-1.5 text-sm font-medium text-rose-600 hover:bg-rose-50"
            >
              <X size={15} /> Excluir
            </button>
          )}
        </div>
      </div>

      <div className="rounded-xl border border-stone-200 bg-white p-5 shadow-sm">
        <div className="flex flex-wrap items-baseline justify-between gap-2">
          <div>
            <h2 className="font-serif text-xl font-semibold text-stone-800">{colaborador.nome}</h2>
            <p className="text-sm text-stone-500">
              R.E. {colaborador.re} · {colaborador.cargo || "Cargo não informado"} · Orientador(a)/Gestor(a): {colaborador.orientadora}
              {ciclo.tipo === "pedagogico" && colaborador.segmento && <> · {SEGMENTOS[colaborador.segmento] || colaborador.segmento}</>}
            </p>
          </div>
          <div className="text-right">
            <p className="text-xs uppercase tracking-wide text-stone-400">Saldo do ciclo {ciclo.ano}</p>
            <p className={`font-mono text-2xl font-bold ${calc.saldoMin >= 0 ? "text-emerald-700" : "text-rose-700"}`}>
              {minutesToHHMM(calc.saldoMin)}
            </p>
          </div>
        </div>
      </div>

      <SectionCard
        title="Horas trabalhadas em eventos do calendário"
        icon={Calendar}
        right={ciclo.tipo === "pedagogico" && colaborador.segmento && (
          <span className="text-xs text-stone-400">Mostrando só eventos de {SEGMENTOS[colaborador.segmento] || colaborador.segmento} (+ eventos gerais)</span>
        )}
      >
        <table className="w-full text-sm">
          <thead>
            <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
              <th className="pb-2 font-medium">Data</th>
              <th className="pb-2 font-medium">Atividade</th>
              <th className="pb-2 pl-4 text-right font-medium">Hs trabalhadas</th>
              <th className="pb-2 pl-4 text-right font-medium">+50%</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {calc.eventosAplicaveis.map((ev) => {
              const min = toMinutes(colaborador.eventHours?.[ev.id]);
              return (
                <tr key={ev.id}>
                  <td className="py-2 text-stone-500">{ev.data ? fmtDate(ev.data) : ev.mes}</td>
                  <td className="py-2 text-stone-700">{ev.label}</td>
                  <td className="py-2 pl-4 text-right">
                    <TimeInput
                      value={colaborador.eventHours?.[ev.id]}
                      disabled={travado}
                      onChange={(v) => setEventHour(ev.id, v)}
                    />
                  </td>
                  <td className="py-2 pl-4 text-right font-mono text-stone-500">{minutesToHHMM(min * 0.5)}</td>
                </tr>
              );
            })}
          </tbody>
          <tfoot>
            <tr className="border-t border-stone-200 font-semibold text-stone-800">
              <td className="pt-2" colSpan={2}>Total compensado (com acréscimo)</td>
              <td className="pt-2 pl-4 text-right font-mono" colSpan={2}>{minutesToHHMM(calc.compensadoMin)}</td>
            </tr>
          </tfoot>
        </table>
      </SectionCard>

      <SectionCard title="Horário semanal — ano vigente" icon={Clock}>
        <div className="overflow-x-auto">
          <table className="w-full text-sm">
            <thead>
              <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
                <th className="pb-2 font-medium">Dia</th>
                <th className="pb-2 text-center font-medium">Entrada 1</th>
                <th className="pb-2 text-center font-medium">Saída 1</th>
                <th className="pb-2 text-center font-medium">Entrada 2</th>
                <th className="pb-2 text-center font-medium">Saída 2</th>
                {calc.usaAnoAnteriorNoRecesso && <th className="pb-2 text-center font-medium">Desconto</th>}
                <th className="pb-2 pl-4 text-right font-medium">Total</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {DIAS.map((d) => {
                const day = colaborador.horarioAtual[d.key];
                const min = dayTotalMinutes(day);
                const campos = calc.usaAnoAnteriorNoRecesso ? ["e1", "s1", "e2", "s2", "desconto"] : ["e1", "s1", "e2", "s2"];
                return (
                  <tr key={d.key}>
                    <td className="py-1.5 text-stone-600">{d.label}</td>
                    {campos.map((campo) => (
                      <td key={campo} className="py-1.5 text-center">
                        <TimeInput value={day[campo]} disabled={travado} onChange={(v) => setHorario("horarioAtual", d.key, campo, v)} />
                      </td>
                    ))}
                    <td className="py-1.5 pl-4 text-right font-mono text-stone-500">{minutesToHHMM(min)}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </SectionCard>

      <SectionCard
        title="Pontes e feriados a compensar"
        icon={Calendar}
        right={<span className="text-xs text-stone-400">Editável — ajuste se o(a) colaborador(a) trabalhou ou estava de férias nesse dia</span>}
      >
        <table className="w-full text-sm">
          <thead>
            <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
              <th className="pb-2 font-medium">Data</th>
              <th className="pb-2 font-medium">Dia</th>
              <th className="pb-2 font-medium">Evento</th>
              <th className="pb-2 pl-4 text-right font-medium">Horas a compensar</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {calc.pontesRows.map((r) => (
              <tr key={r.id}>
                <td className="py-2 text-stone-500">{fmtDate(r.data)}</td>
                <td className="py-2 text-stone-500">{DIAS.find((d) => d.key === r.dayKey)?.label}</td>
                <td className="py-2 text-stone-700">{r.label}</td>
                <td className="py-2 pl-4 text-right">
                  <div className="flex items-center justify-end gap-2">
                    <TimeInput
                      value={colaborador.overridesCompensar?.[r.id] || minutesToHHMM(r.automatico)}
                      disabled={travado}
                      onChange={(v) => setOverrideCompensar(r.id, v)}
                    />
                    {r.temOverride && !travado && (
                      <button
                        onClick={() => setOverrideCompensar(r.id, "")}
                        className="text-xs font-medium text-blue-800 hover:underline"
                        title={`Automático: ${minutesToHHMM(r.automatico)}`}
                      >
                        Restaurar
                      </button>
                    )}
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </SectionCard>

      <SectionCard
        title="Recesso escolar a compensar"
        icon={Calendar}
        right={
          <span className="text-xs text-stone-400">
            {calc.usaAnoAnteriorNoRecesso ? "Calculado com o horário do ano anterior" : "Calculado com o horário semanal atual"} — editável
          </span>
        }
      >
        {calc.usaAnoAnteriorNoRecesso && (
        <div className="mb-4 overflow-x-auto rounded-lg border border-amber-100 bg-amber-50 p-3">
          <p className="mb-2 text-xs font-medium text-amber-800">Horário vigente no ano anterior (usado só para calcular o recesso)</p>
          <table className="w-full text-sm">
            <tbody className="divide-y divide-amber-100">
              {DIAS.map((d) => (
                <tr key={d.key}>
                  <td className="py-1 pr-3 text-stone-600">{d.label}</td>
                  <td className="py-1 text-right">
                    <input
                      type="text"
                      placeholder="--:--"
                      disabled={travado}
                      value={colaborador.horarioAnoAnterior?.[d.key]?.total || ""}
                      onChange={(e) =>
                        onUpdate({
                          ...colaborador,
                          horarioAnoAnterior: {
                            ...colaborador.horarioAnoAnterior,
                            [d.key]: { ...colaborador.horarioAnoAnterior[d.key], total: e.target.value },
                          },
                        })
                      }
                      className="w-20 rounded-md border border-amber-200 bg-white px-2 py-1 text-center font-mono text-sm focus:border-amber-500 focus:outline-none"
                    />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        )}
        <table className="w-full text-sm">
          <thead>
            <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
              <th className="pb-2 font-medium">Data</th>
              <th className="pb-2 font-medium">Dia</th>
              <th className="pb-2 pl-4 text-right font-medium">Horas a compensar</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {calc.recessoRows.map((r) => (
              <tr key={r.id}>
                <td className="py-2 text-stone-500">{fmtDate(r.data)}</td>
                <td className="py-2 text-stone-500">{DIAS.find((d) => d.key === r.dayKey)?.label}</td>
                <td className="py-2 pl-4 text-right">
                  <div className="flex items-center justify-end gap-2">
                    <TimeInput
                      value={colaborador.overridesCompensar?.[r.id] || minutesToHHMM(r.automatico)}
                      disabled={travado}
                      onChange={(v) => setOverrideCompensar(r.id, v)}
                    />
                    {r.temOverride && !travado && (
                      <button
                        onClick={() => setOverrideCompensar(r.id, "")}
                        className="text-xs font-medium text-blue-800 hover:underline"
                        title={`Automático: ${minutesToHHMM(r.automatico)}`}
                      >
                        Restaurar
                      </button>
                    )}
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr className="border-t border-stone-200 font-semibold text-stone-800">
              <td className="pt-2" colSpan={2}>Total a compensar (pontes + recesso)</td>
              <td className="pt-2 pl-4 text-right font-mono">{minutesToHHMM(calc.aCompensarMin)}</td>
            </tr>
          </tfoot>
        </table>
      </SectionCard>

      {colaborador.status === "rascunho" && colaborador.motivoDevolucao && (
        <div className="flex items-start gap-2 rounded-xl border border-rose-200 bg-rose-50 p-4 text-sm text-rose-800">
          <AlertCircle size={16} className="mt-0.5 flex-shrink-0" />
          <div><span className="font-medium">Devolvido pelo DP:</span> {colaborador.motivoDevolucao}</div>
        </div>
      )}

      {!travado && colaborador.status === "rascunho" && (
        <div className="flex items-center justify-between rounded-xl border border-blue-100 bg-blue-50 p-4">
          <div className="flex items-center gap-2 text-sm text-blue-900">
            <Send size={16} />
            Quando terminar de preencher, envie para revisão do DP.
          </div>
          <button
            onClick={() => onMudarStatus("em_revisao")}
            className="flex items-center gap-1.5 rounded-lg bg-blue-900 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800"
          >
            Enviar para revisão <ChevronRight size={15} />
          </button>
        </div>
      )}
      {colaborador.status === "em_revisao" && (
        <RevisaoRH
          podeAgir={podeAgirRH && !travado}
          onAprovar={() => onMudarStatus("aguardando")}
          onDevolver={(motivo) => onMudarStatus("rascunho", { motivoDevolucao: motivo || "Sem motivo informado." })}
        />
      )}
      {colaborador.status === "aguardando" && (
        <AssinaturaMock colaborador={colaborador} onUpdate={onUpdate} disabled={ciclo.statusCiclo === "encerrado"} ciclo={ciclo} diretores={diretores} session={session} />
      )}

      <SectionCard title="Histórico de alterações deste colaborador" icon={History}>
        {(historico || []).filter((h) => h.colaboradorId === colaborador.id).length === 0 ? (
          <p className="text-sm text-stone-400">Nenhuma alteração registrada ainda.</p>
        ) : (
          <div className="max-h-64 overflow-y-auto">
            <table className="w-full text-sm">
              <thead>
                <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
                  <th className="pb-2 font-medium">Quando</th>
                  <th className="pb-2 font-medium">Quem</th>
                  <th className="pb-2 font-medium">Campo</th>
                  <th className="pb-2 font-medium">De</th>
                  <th className="pb-2 font-medium">Para</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-stone-100">
                {historico
                  .filter((h) => h.colaboradorId === colaborador.id)
                  .slice()
                  .reverse()
                  .slice(0, 30)
                  .map((h) => (
                    <tr key={h.id}>
                      <td className="py-1.5 pr-3 text-stone-400">{fmtDateTime(h.timestamp)}</td>
                      <td className="py-1.5 pr-3 text-stone-600">{h.usuario}</td>
                      <td className="py-1.5 pr-3 text-stone-700">{h.campo}</td>
                      <td className="py-1.5 pr-3 font-mono text-rose-600">{h.de}</td>
                      <td className="py-1.5 pr-3 font-mono text-emerald-700">{h.para}</td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>
        )}
      </SectionCard>

      {/* Bloco só aparece na impressão — linhas de assinatura física, além da eletrônica */}
      <div className="print-only mt-8">
        <p className="mb-8 text-right text-sm">São Paulo, _____ de _______________ de {ciclo.ano}.</p>
        <div className="grid grid-cols-2 gap-x-10 gap-y-10 text-center text-sm">
          <div>
            <p className="border-t border-stone-800 pt-1">{colaborador.orientadora || "Gestor(a)/Orientador(a)"}</p>
            <p className="text-xs text-stone-500">Gestor(a) / Orientador(a)</p>
          </div>
          <div>
            <p className="border-t border-stone-800 pt-1">&nbsp;</p>
            <p className="text-xs text-stone-500">{diretoresResponsaveis(ciclo.tipo, diretores || []).geral?.nome || "Diretor(a) Geral"}</p>
          </div>
          <div>
            <p className="border-t border-stone-800 pt-1">&nbsp;</p>
            <p className="text-xs text-stone-500">{diretoresResponsaveis(ciclo.tipo, diretores || []).especifico?.nome || PAPEL_DIRETOR[ciclo.tipo]}</p>
          </div>
          <div>
            <p className="border-t border-stone-800 pt-1">{colaborador.nome}</p>
            <p className="text-xs text-stone-500">Colaborador(a) — R.E. {colaborador.re}</p>
          </div>
        </div>
      </div>
    </div>
  );
}

function AssinaturaMock({ colaborador, onUpdate, disabled, ciclo, diretores, session }) {
  const assinantes = colaborador.assinantes || { gestor: false, diretoria1: false, diretoria2: false, colaborador: false };
  const { geral, especifico } = diretoresResponsaveis(ciclo.tipo, diretores || []);

  const marcar = (quem) => {
    const novo = { ...assinantes, [quem]: true };
    const status = novo.gestor && novo.diretoria1 && novo.diretoria2 && novo.colaborador ? "assinado" : "aguardando";
    onUpdate({ ...colaborador, assinantes: novo, status });
  };

  const souRH = session?.tipo === "rh";
  const souGestorDele = session?.tipo === "gestor" && session.id === colaborador.gestorId;
  const podeClicar = {
    gestor: souRH || souGestorDele,
    diretoria1: souRH || (session?.tipo === "diretoria" && session.id === geral?.id),
    diretoria2: souRH || (session?.tipo === "diretoria" && session.id === especifico?.id),
    colaborador: souRH || souGestorDele || session?.tipo === "diretoria",
  };

  const BOTOES = [
    { key: "gestor", label: `Assinatura — ${colaborador.orientadora || "Gestor(a)/Orientador(a)"}`, disponivel: true },
    { key: "diretoria1", label: `Assinatura — ${geral?.nome || "Diretor(a) Geral"} (Geral)`, disponivel: !!geral },
    { key: "diretoria2", label: `Assinatura — ${especifico?.nome || "sem diretor(a) cadastrado(a)"} (${PAPEL_DIRETOR[ciclo.tipo] || ciclo.tipo})`, disponivel: !!especifico },
    { key: "colaborador", label: "Assinatura do(a) Colaborador(a)", disponivel: true },
  ];

  return (
    <div className="rounded-xl border border-amber-200 bg-amber-50 p-5 no-print">
      <div className="mb-3 flex items-center gap-2 text-amber-900">
        <PenLine size={16} />
        <p className="text-sm font-medium">
          Documento enviado para assinatura eletrônica — simulação do fluxo (em produção, integraria com Clicksign, Autentique ou D4Sign).
        </p>
      </div>
      <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
        {BOTOES.map((b) => (
          <button
            key={b.key}
            disabled={assinantes[b.key] || disabled || !b.disponivel || !podeClicar[b.key]}
            onClick={() => marcar(b.key)}
            title={!podeClicar[b.key] && !assinantes[b.key] ? "Só quem é responsável por essa assinatura pode confirmar" : ""}
            className="flex items-center justify-center gap-2 rounded-lg border border-amber-300 bg-white px-3 py-2 text-sm font-medium text-amber-900 disabled:cursor-not-allowed disabled:opacity-50"
          >
            {assinantes[b.key] ? <CheckCircle2 size={15} className="text-emerald-600" /> : <Circle size={15} />}
            {b.label}
          </button>
        ))}
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Painel: revisão do RH (aprovação em duas etapas)
// ---------------------------------------------------------------------------
function RevisaoRH({ podeAgir, onAprovar, onDevolver }) {
  const [motivo, setMotivo] = useState("");
  return (
    <div className="rounded-xl border border-sky-200 bg-sky-50 p-5">
      <div className="mb-3 flex items-center gap-2 text-sky-900">
        <AlertCircle size={16} />
        <p className="text-sm font-medium">
          {podeAgir
            ? "Revise os dados abaixo. Aprovando, o acordo segue para assinatura; devolvendo, volta para o gestor corrigir."
            : "Este acordo está em revisão pelo DP antes de seguir para assinatura."}
        </p>
      </div>
      {podeAgir && (
        <div className="space-y-2.5">
          <button
            onClick={onAprovar}
            className="flex w-full items-center justify-center gap-2 rounded-lg bg-emerald-700 px-3 py-2 text-sm font-medium text-white hover:bg-emerald-800"
          >
            <CheckCircle2 size={15} /> Aprovar e liberar para assinatura
          </button>
          <div className="flex flex-col gap-2 sm:flex-row">
            <input
              type="text"
              value={motivo}
              onChange={(e) => setMotivo(e.target.value)}
              placeholder="Motivo da devolução (opcional)"
              className="flex-1 rounded-lg border border-sky-200 bg-white px-3 py-2 text-sm focus:border-sky-500 focus:outline-none"
            />
            <button
              onClick={() => onDevolver(motivo)}
              className="rounded-lg border border-sky-300 bg-white px-3 py-2 text-sm font-medium text-sky-800 hover:bg-sky-100"
            >
              Devolver ao gestor
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tela: lista de colaboradores do gestor
// ---------------------------------------------------------------------------
function EventosEditor({ eventos, onUpdate, encerrado }) {
  const addRow = () => onUpdate([...eventos, { id: `e${Date.now()}`, data: "2026-01-01", label: "" }]);
  const updateRow = (id, campo, valor) => onUpdate(eventos.map((e) => (e.id === id ? { ...e, [campo]: valor } : e)));
  const removeRow = (id) => onUpdate(eventos.filter((e) => e.id !== id));

  return (
    <SectionCard
      title="Atividades do período de compensação"
      icon={Calendar}
      right={
        !encerrado && (
          <button onClick={addRow} className="flex items-center gap-1 text-xs font-medium text-blue-800 hover:underline">
            <Plus size={13} /> Adicionar
          </button>
        )
      }
    >
      <p className="mb-3 text-xs text-amber-700">
        Atenção: essas atividades são do calendário compartilhado — alterar aqui também muda o que aparece para todos os
        colaboradores vinculados a este mesmo calendário, inclusive de outros gestores (se houver).
      </p>
      <table className="w-full text-sm">
        <thead>
          <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
            <th className="pb-2 font-medium">Data</th>
            <th className="pb-2 font-medium">Atividade</th>
            <th className="pb-2 w-8" />
          </tr>
        </thead>
        <tbody className="divide-y divide-stone-100">
          {eventos.map((e) => (
            <tr key={e.id}>
              <td className="py-1.5 pr-3">
                <DateTextInput
                  value={e.data || ""}
                  disabled={encerrado}
                  onChange={(iso) => updateRow(e.id, "data", iso)}
                />
              </td>
              <td className="py-1.5 pr-3">
                <input
                  type="text"
                  value={e.label}
                  disabled={encerrado}
                  placeholder="Ex: Feira do Livro"
                  onChange={(ev) => updateRow(e.id, "label", ev.target.value)}
                  className="w-full rounded-md border border-stone-300 px-2 py-1 text-sm disabled:bg-stone-50"
                />
              </td>
              <td className="py-1.5 text-right">
                {!encerrado && (
                  <button onClick={() => removeRow(e.id)} className="text-stone-300 hover:text-rose-500">
                    <X size={15} />
                  </button>
                )}
              </td>
            </tr>
          ))}
          {eventos.length === 0 && (
            <tr><td colSpan={3} className="py-3 text-center text-stone-400">Nenhuma atividade cadastrada ainda.</td></tr>
          )}
        </tbody>
      </table>
    </SectionCard>
  );
}

function GestorView({ gestorId, gestorNome, colaboradores, ciclo, onSelect, onNovo, onEditarEventos }) {
  const [editandoEventos, setEditandoEventos] = useState(false);
  const meus = colaboradores.filter((c) => c.gestorId === gestorId);
  const encerrado = ciclo.statusCiclo === "encerrado";
  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="font-serif text-xl font-semibold text-stone-800">Meus colaboradores</h2>
          <p className="text-sm text-stone-500">{meus.length} colaborador(es) neste ciclo · {gestorNome} · {ciclo.nome}</p>
        </div>
        <div className="flex gap-2">
          <button
            onClick={() => setEditandoEventos(!editandoEventos)}
            className="flex items-center gap-1.5 rounded-lg border border-stone-300 bg-white px-3.5 py-2 text-sm font-medium text-stone-700 hover:bg-stone-50"
          >
            <Calendar size={16} /> {editandoEventos ? "Fechar edição do calendário" : "Editar atividades do calendário"}
          </button>
          <button
            onClick={onNovo}
            className="flex items-center gap-1.5 rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800"
          >
            <Plus size={16} /> Novo colaborador
          </button>
        </div>
      </div>

      {editandoEventos && (
        <EventosEditor eventos={ciclo.eventos} onUpdate={onEditarEventos} encerrado={encerrado} />
      )}

      <div className="overflow-hidden rounded-xl border border-stone-200 bg-white shadow-sm">
        <table className="w-full text-sm">
          <thead className="bg-stone-50 text-left text-xs uppercase tracking-wide text-stone-400">
            <tr>
              <th className="px-5 py-3 font-medium">Colaborador</th>
              <th className="px-5 py-3 font-medium">R.E.</th>
              <th className="px-5 py-3 font-medium">Cargo</th>
              <th className="px-5 py-3 font-medium">Saldo</th>
              <th className="px-5 py-3 font-medium">Status</th>
              <th className="px-5 py-3" />
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {meus.map((c) => (
              <LinhaColaborador key={c.id} colaborador={c} ciclo={ciclo} onSelect={() => onSelect(c.id)} />
            ))}
            {meus.length === 0 && (
              <tr><td colSpan={6} className="px-5 py-8 text-center text-stone-400">Nenhum colaborador cadastrado ainda.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function LinhaColaborador({ colaborador, ciclo, onSelect }) {
  const calc = useCalculo(colaborador, ciclo);
  return (
    <tr onClick={onSelect} className="cursor-pointer hover:bg-stone-50">
      <td className="px-5 py-3 font-medium text-stone-800">{colaborador.nome}</td>
      <td className="px-5 py-3 text-stone-500">{colaborador.re}</td>
      <td className="px-5 py-3 text-stone-500">{colaborador.cargo || "—"}</td>
      <td className={`px-5 py-3 font-mono ${calc.saldoMin >= 0 ? "text-emerald-700" : "text-rose-700"}`}>
        {minutesToHHMM(calc.saldoMin)}
      </td>
      <td className="px-5 py-3"><StatusPill status={colaborador.status} /></td>
      <td className="px-5 py-3 text-right text-stone-300"><ChevronRight size={16} /></td>
    </tr>
  );
}

// ---------------------------------------------------------------------------
// Tela: visão geral do RH
// ---------------------------------------------------------------------------
function NovoColaboradorForm({ gestores, onCriar, onCancelar }) {
  const [nome, setNome] = useState("");
  const [re, setRe] = useState("");
  const [cargo, setCargo] = useState("");
  const [gestorId, setGestorId] = useState(gestores[0]?.id || "");
  const [orientador, setOrientador] = useState(gestores[0]?.nome || "");
  const [segmento, setSegmento] = useState("");
  const [erro, setErro] = useState("");

  const gestorSelecionado = gestores.find((g) => g.id === gestorId);
  const ehPedagogico = gestorSelecionado?.tipo === "pedagogico";

  const escolherGestor = (id) => {
    setGestorId(id);
    const g = gestores.find((x) => x.id === id);
    setOrientador(g?.nome || "");
    if (g?.tipo !== "pedagogico") setSegmento("");
  };

  const criar = () => {
    if (!nome.trim() || !re.trim() || !gestorId) { setErro("Preencha nome, R.E. e o gestor vinculado."); return; }
    onCriar({ nome: nome.trim(), re: re.trim(), cargo: cargo.trim(), gestorId, orientadora: orientador.trim(), segmento });
  };

  return (
    <SectionCard title="Cadastrar novo(a) colaborador(a)" icon={Users}>
      <div className="grid gap-3 sm:grid-cols-2">
        <div>
          <label className="mb-1 block text-xs font-medium text-stone-500">Nome completo</label>
          <input type="text" value={nome} onChange={(e) => setNome(e.target.value)}
            className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm focus:border-blue-700 focus:outline-none" />
        </div>
        <div>
          <label className="mb-1 block text-xs font-medium text-stone-500">R.E.</label>
          <input type="text" value={re} onChange={(e) => setRe(e.target.value)}
            className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm focus:border-blue-700 focus:outline-none" />
        </div>
        <div>
          <label className="mb-1 block text-xs font-medium text-stone-500">Cargo</label>
          <input type="text" value={cargo} onChange={(e) => setCargo(e.target.value)} placeholder="Ex: Professora, Assistente Administrativo"
            className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm focus:border-blue-700 focus:outline-none" />
        </div>
        <div>
          <label className="mb-1 block text-xs font-medium text-stone-500">Gestor(a) / Orientador(a)</label>
          <select value={gestorId} onChange={(e) => escolherGestor(e.target.value)} className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm">
            {gestores.map((g) => <option key={g.id} value={g.id}>{g.nome} — {TIPOS_GESTOR[g.tipo]?.label}</option>)}
          </select>
        </div>
        {ehPedagogico && (
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Segmento</label>
            <select value={segmento} onChange={(e) => setSegmento(e.target.value)} className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm">
              <option value="">— não informado —</option>
              {Object.entries(SEGMENTOS).map(([k, label]) => <option key={k} value={k}>{label}</option>)}
            </select>
          </div>
        )}
      </div>
      {erro && <p className="mt-2 text-xs text-rose-600">{erro}</p>}
      <div className="mt-3 flex gap-2">
        <button onClick={criar} className="flex items-center gap-1.5 rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800">
          <Plus size={15} /> Cadastrar
        </button>
        <button onClick={onCancelar} className="rounded-lg border border-stone-300 px-3.5 py-2 text-sm text-stone-600 hover:bg-stone-50">
          Cancelar
        </button>
      </div>
    </SectionCard>
  );
}

function ImportarPlanilha({ gestores, calendarios, colaboradoresExistentes, onImportar, onCancelar }) {
  const [grupos, setGrupos] = useState(null);
  const [erro, setErro] = useState("");
  const [carregando, setCarregando] = useState(false);
  const [resumo, setResumo] = useState(null);

  const handleArquivo = async (file) => {
    if (!file) return;
    setCarregando(true);
    setErro("");
    setResumo(null);
    try {
      const { grupos: novosGrupos, erro: erroParse } = await parsePlanilhaColaboradores(file, gestores);
      if (erroParse) { setErro(erroParse); setGrupos(null); }
      else setGrupos(novosGrupos);
    } catch (e) {
      setErro("Não consegui ler esse arquivo. Confirme que é um .xlsx válido, no mesmo formato do exemplo.");
      setGrupos(null);
    } finally {
      setCarregando(false);
    }
  };

  const atualizarGestor = (re, gestorId) => {
    setGrupos(grupos.map((g) => (g.re === re ? { ...g, gestorId } : g)));
  };

  const confirmar = () => {
    const jaExistentes = new Set(colaboradoresExistentes.map((c) => c.re));
    const prontos = grupos.filter((g) => g.gestorId && !jaExistentes.has(g.re));
    const ignoradosSemGestor = grupos.filter((g) => !g.gestorId).length;
    const ignoradosDuplicados = grupos.filter((g) => g.gestorId && jaExistentes.has(g.re)).length;
    onImportar(prontos);
    setResumo({ importados: prontos.length, ignoradosSemGestor, ignoradosDuplicados });
    setGrupos(null);
  };

  return (
    <SectionCard title="Importar colaboradores de uma planilha" icon={Upload}>
      {!grupos && !resumo && (
        <div>
          <p className="mb-3 text-sm text-stone-500">
            Envie um .xlsx com uma linha por dia da semana, nas colunas: RE, Nome completo, Cargo, Gestor/Orientador,
            <span className="font-medium text-stone-700"> Calendário vinculado</span> (escreva "Pedagógico" ou "Administrativo"),
            <span className="font-medium text-stone-700"> Segmento</span> (só para pedagógico — Infantil, Fundamental 1, 2, 3 ou Médio), dia da semana,
            horário entrada, horário saída almoço, horário retorno almoço, horário saída.
          </p>
          <input
            type="file"
            accept=".xlsx,.xls"
            disabled={carregando}
            onChange={(e) => handleArquivo(e.target.files?.[0])}
            className="block w-full text-sm text-stone-600 file:mr-3 file:rounded-lg file:border-0 file:bg-blue-900 file:px-3.5 file:py-2 file:text-sm file:font-medium file:text-white hover:file:bg-blue-800"
          />
          {carregando && <p className="mt-2 flex items-center gap-1.5 text-sm text-stone-400"><Loader2 size={14} className="animate-spin" /> Lendo planilha…</p>}
          {erro && (
            <p className="mt-2 flex items-center gap-1.5 text-sm text-rose-600"><FileWarning size={14} /> {erro}</p>
          )}
        </div>
      )}

      {grupos && (
        <div className="space-y-3">
          <p className="text-sm text-stone-600">
            Encontrei <span className="font-semibold">{grupos.length}</span> colaborador(es) na planilha. Confira o vínculo de gestor(a) de cada um antes de confirmar
            — quem não tiver um gestor correspondente ao cadastro atual fica marcado em vermelho e precisa ser ajustado aqui.
          </p>
          <div className="overflow-hidden rounded-lg border border-stone-200">
            <table className="w-full text-sm">
              <thead className="bg-stone-50 text-left text-xs uppercase tracking-wide text-stone-400">
                <tr>
                  <th className="px-3 py-2 font-medium">RE</th>
                  <th className="px-3 py-2 font-medium">Nome</th>
                  <th className="px-3 py-2 font-medium">Cargo</th>
                  <th className="px-3 py-2 font-medium">Dias lidos</th>
                  <th className="px-3 py-2 font-medium">Calendário (planilha)</th>
                  <th className="px-3 py-2 font-medium">Segmento</th>
                  <th className="px-3 py-2 font-medium">Gestor(a) vinculado(a)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-stone-100">
                {grupos.map((g) => {
                  const jaExiste = colaboradoresExistentes.some((c) => c.re === g.re);
                  const gestorSelecionado = gestores.find((gs) => gs.id === g.gestorId);
                  const calGestor = calendarios.find((c) => c.id === gestorSelecionado?.calendarioId);
                  const divergente = g.tipoPlanilha && calGestor && calGestor.tipo !== g.tipoPlanilha;
                  const tipoInfo = TIPOS_GESTOR[g.tipoPlanilha] || {};
                  return (
                    <tr key={g.re} className={!g.gestorId ? "bg-rose-50" : jaExiste ? "bg-amber-50" : ""}>
                      <td className="px-3 py-2 font-mono text-stone-600">{g.re}</td>
                      <td className="px-3 py-2 text-stone-800">{g.nome}</td>
                      <td className="px-3 py-2 text-stone-500">{g.cargo || "—"}</td>
                      <td className="px-3 py-2 text-stone-500">{g.diasPreenchidos.length}</td>
                      <td className="px-3 py-2">
                        {g.tipoPlanilha ? (
                          <span className={`rounded-full px-2 py-0.5 text-xs font-medium ${tipoInfo.bg} ${tipoInfo.color}`}>{tipoInfo.label}</span>
                        ) : (
                          <span className="text-xs text-stone-400">não informado{g.tipoTexto ? ` ("${g.tipoTexto}")` : ""}</span>
                        )}
                        {divergente && (
                          <p className="mt-1 flex items-center gap-1 text-xs text-rose-600">
                            <FileWarning size={11} /> planilha diz {TIPOS_GESTOR[g.tipoPlanilha]?.label}, mas {gestorSelecionado?.nome} usa {TIPOS_GESTOR[calGestor.tipo]?.label}
                          </p>
                        )}
                      </td>
                      <td className="px-3 py-2 text-stone-500">
                        {g.tipoPlanilha === "pedagogico" || (!g.tipoPlanilha && calGestor?.tipo === "pedagogico")
                          ? (SEGMENTOS[g.segmento] || (g.segmentoTexto ? `não reconhecido ("${g.segmentoTexto}")` : "—"))
                          : "—"}
                      </td>
                      <td className="px-3 py-2">
                        <select
                          value={g.gestorId || ""}
                          onChange={(e) => atualizarGestor(g.re, e.target.value)}
                          className={`rounded-md border px-2 py-1 text-xs ${!g.gestorId ? "border-rose-300" : "border-stone-300"}`}
                        >
                          <option value="">— não encontrado ({g.gestorTexto || "em branco"}) —</option>
                          {gestores.map((gs) => <option key={gs.id} value={gs.id}>{gs.nome}</option>)}
                        </select>
                        {jaExiste && <p className="mt-1 text-xs text-amber-700">RE já cadastrado — será ignorado.</p>}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div className="flex gap-2">
            <button onClick={confirmar} className="flex items-center gap-1.5 rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800">
              <CheckCircle2 size={15} /> Confirmar importação
            </button>
            <button onClick={() => { setGrupos(null); onCancelar(); }} className="rounded-lg border border-stone-300 px-3.5 py-2 text-sm text-stone-600 hover:bg-stone-50">
              Cancelar
            </button>
          </div>
        </div>
      )}

      {resumo && (
        <div className="space-y-2">
          <p className="flex items-center gap-1.5 text-sm text-emerald-700">
            <CheckCircle2 size={15} /> {resumo.importados} colaborador(es) importado(s) com sucesso.
          </p>
          {resumo.ignoradosSemGestor > 0 && (
            <p className="flex items-center gap-1.5 text-sm text-rose-600"><FileWarning size={14} /> {resumo.ignoradosSemGestor} ignorado(s) por falta de gestor vinculado.</p>
          )}
          {resumo.ignoradosDuplicados > 0 && (
            <p className="flex items-center gap-1.5 text-sm text-amber-700"><FileWarning size={14} /> {resumo.ignoradosDuplicados} ignorado(s) por já existir esse R.E.</p>
          )}
          <button onClick={onCancelar} className="rounded-lg border border-stone-300 px-3.5 py-2 text-sm text-stone-600 hover:bg-stone-50">Fechar</button>
        </div>
      )}
    </SectionCard>
  );
}

function RHOverview({ colaboradores, cicloMeta, calendarios, gestores, onSelect, onCriarColaborador, onImportarColaboradores }) {
  const [novoAberto, setNovoAberto] = useState(false);
  const [importarAberto, setImportarAberto] = useState(false);
  const porStatus = colaboradores.reduce(
    (acc, c) => ({ ...acc, [c.status]: (acc[c.status] || 0) + 1 }),
    {}
  );
  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="font-serif text-xl font-semibold text-stone-800">Visão geral — ciclo {cicloMeta.ano}</h2>
          <p className="text-sm text-stone-500">Protótipo com {colaboradores.length} colaboradores de exemplo (em produção: ~300)</p>
        </div>
        <div className="flex gap-2">
          {!importarAberto && (
            <button
              onClick={() => { setImportarAberto(true); setNovoAberto(false); }}
              className="flex items-center gap-1.5 rounded-lg border border-stone-300 bg-white px-3.5 py-2 text-sm font-medium text-stone-700 hover:bg-stone-50"
            >
              <Upload size={16} /> Importar planilha
            </button>
          )}
          {!novoAberto && (
            <button
              onClick={() => { setNovoAberto(true); setImportarAberto(false); }}
              className="flex items-center gap-1.5 rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800"
            >
              <Plus size={16} /> Novo colaborador
            </button>
          )}
        </div>
      </div>

      {novoAberto && (
        <NovoColaboradorForm
          gestores={gestores}
          onCriar={(dados) => { onCriarColaborador(dados); setNovoAberto(false); }}
          onCancelar={() => setNovoAberto(false)}
        />
      )}

      {importarAberto && (
        <ImportarPlanilha
          gestores={gestores}
          calendarios={calendarios}
          colaboradoresExistentes={colaboradores}
          onImportar={onImportarColaboradores}
          onCancelar={() => setImportarAberto(false)}
        />
      )}

      <div className="grid grid-cols-2 gap-4 sm:grid-cols-4">
        {Object.entries(STATUS).map(([key, s]) => (
          <div key={key} className="rounded-xl border border-stone-200 bg-white p-4 shadow-sm">
            <div className={`mb-2 inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 text-xs font-medium ${s.bg} ${s.color}`}>
              <s.icon size={13} /> {s.label}
            </div>
            <p className="font-mono text-2xl font-bold text-stone-800">{porStatus[key] || 0}</p>
          </div>
        ))}
      </div>

      <div className="overflow-hidden rounded-xl border border-stone-200 bg-white shadow-sm">
        <table className="w-full text-sm">
          <thead className="bg-stone-50 text-left text-xs uppercase tracking-wide text-stone-400">
            <tr>
              <th className="px-5 py-3 font-medium">Colaborador</th>
              <th className="px-5 py-3 font-medium">Cargo</th>
              <th className="px-5 py-3 font-medium">Gestor(a)</th>
              <th className="px-5 py-3 font-medium">Calendário</th>
              <th className="px-5 py-3 font-medium">Saldo</th>
              <th className="px-5 py-3 font-medium">Status</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {colaboradores.map((c) => {
              const gestor = gestores.find((g) => g.id === c.gestorId);
              const calResolvido = calendarioDoColaborador(c, gestores, calendarios, cicloMeta);
              const tipoInfo = TIPOS_GESTOR[gestor?.tipo] || {};
              return (
                <tr key={c.id} onClick={() => onSelect(c.id)} className="cursor-pointer hover:bg-stone-50">
                  <td className="px-5 py-3 font-medium text-stone-800">{c.nome}</td>
                  <td className="px-5 py-3 text-stone-500">{c.cargo || "—"}</td>
                  <td className="px-5 py-3 text-stone-500">{gestor?.nome}</td>
                  <td className="px-5 py-3">
                    <span className={`rounded-full px-2 py-0.5 text-xs font-medium ${tipoInfo.bg || "bg-stone-100"} ${tipoInfo.color || "text-stone-500"}`}>
                      {calResolvido.nome}
                    </span>
                  </td>
                  <td className="px-5 py-3 font-mono text-stone-600">
                    <SaldoCell colaborador={c} ciclo={calResolvido} />
                  </td>
                  <td className="px-5 py-3"><StatusPill status={c.status} /></td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}
function SaldoCell({ colaborador, ciclo }) {
  const calc = useCalculo(colaborador, ciclo);
  return <span className={calc.saldoMin >= 0 ? "text-emerald-700" : "text-rose-700"}>{minutesToHHMM(calc.saldoMin)}</span>;
}

// ---------------------------------------------------------------------------
// Tela: calendário do ciclo (RH)
// ---------------------------------------------------------------------------
function ImportarCalendarioPlanilha({ calendario, onImportar, onCancelar }) {
  const [linhas, setLinhas] = useState(null);
  const [erro, setErro] = useState("");
  const [carregando, setCarregando] = useState(false);
  const [resumo, setResumo] = useState(null);

  const handleArquivo = async (file) => {
    if (!file) return;
    setCarregando(true);
    setErro("");
    setResumo(null);
    try {
      const { linhas: novas, erro: erroParse } = await parsePlanilhaCalendario(file);
      if (erroParse) { setErro(erroParse); setLinhas(null); }
      else setLinhas(novas);
    } catch (e) {
      setErro("Não consegui ler esse arquivo. Confirme que é um .xlsx válido.");
      setLinhas(null);
    } finally {
      setCarregando(false);
    }
  };

  const atualizarLista = (id, lista) => setLinhas(linhas.map((l) => (l.id === id ? { ...l, lista } : l)));

  const confirmar = () => {
    onImportar(linhas);
    setResumo({ total: linhas.length });
    setLinhas(null);
  };

  const LISTA_LABEL = { eventos: "Evento", pontes: "Ponte", recesso: "Recesso" };

  return (
    <SectionCard title={`Importar planilha para o calendário "${calendario.nome}"`} icon={Upload}>
      {!linhas && !resumo && (
        <div>
          <p className="mb-3 text-sm text-stone-500">
            Envie um .xlsx com as colunas: <span className="font-medium text-stone-700">Data</span> (dd/mm/aaaa),
            <span className="font-medium text-stone-700"> Descrição</span>, <span className="font-medium text-stone-700">Tipo</span> (Evento,
            Ponte ou Recesso){calendario.tipo === "pedagogico" && <> e, opcionalmente, <span className="font-medium text-stone-700">Segmento</span></>}.
            As linhas entram na tabela certa automaticamente conforme o Tipo.
          </p>
          <input
            type="file"
            accept=".xlsx,.xls"
            disabled={carregando}
            onChange={(e) => handleArquivo(e.target.files?.[0])}
            className="block w-full text-sm text-stone-600 file:mr-3 file:rounded-lg file:border-0 file:bg-blue-900 file:px-3.5 file:py-2 file:text-sm file:font-medium file:text-white hover:file:bg-blue-800"
          />
          {carregando && <p className="mt-2 flex items-center gap-1.5 text-sm text-stone-400"><Loader2 size={14} className="animate-spin" /> Lendo planilha…</p>}
          {erro && <p className="mt-2 flex items-center gap-1.5 text-sm text-rose-600"><FileWarning size={14} /> {erro}</p>}
        </div>
      )}

      {linhas && (
        <div className="space-y-3">
          <p className="text-sm text-stone-600">Encontrei <span className="font-semibold">{linhas.length}</span> linha(s). Confira o Tipo de cada uma antes de confirmar.</p>
          <div className="overflow-hidden rounded-lg border border-stone-200">
            <table className="w-full text-sm">
              <thead className="bg-stone-50 text-left text-xs uppercase tracking-wide text-stone-400">
                <tr>
                  <th className="px-3 py-2 font-medium">Data</th>
                  <th className="px-3 py-2 font-medium">Descrição</th>
                  <th className="px-3 py-2 font-medium">Tipo</th>
                  {calendario.tipo === "pedagogico" && <th className="px-3 py-2 font-medium">Segmento</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-stone-100">
                {linhas.map((l) => (
                  <tr key={l.id} className={!l.data ? "bg-rose-50" : ""}>
                    <td className="px-3 py-2 font-mono text-stone-600">{l.data ? fmtDate(l.data) : "data inválida"}</td>
                    <td className="px-3 py-2 text-stone-800">{l.label}</td>
                    <td className="px-3 py-2">
                      <select
                        value={l.lista}
                        onChange={(e) => atualizarLista(l.id, e.target.value)}
                        className="rounded-md border border-stone-300 px-2 py-1 text-xs"
                      >
                        {Object.entries(LISTA_LABEL).map(([k, label]) => <option key={k} value={k}>{label}</option>)}
                      </select>
                    </td>
                    {calendario.tipo === "pedagogico" && (
                      <td className="px-3 py-2 text-stone-500">{SEGMENTOS[l.segmento] || (l.segmentoTexto ? `não reconhecido ("${l.segmentoTexto}")` : "—")}</td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="flex gap-2">
            <button onClick={confirmar} className="flex items-center gap-1.5 rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800">
              <CheckCircle2 size={15} /> Confirmar importação
            </button>
            <button onClick={() => { setLinhas(null); onCancelar(); }} className="rounded-lg border border-stone-300 px-3.5 py-2 text-sm text-stone-600 hover:bg-stone-50">
              Cancelar
            </button>
          </div>
        </div>
      )}

      {resumo && (
        <div className="space-y-2">
          <p className="flex items-center gap-1.5 text-sm text-emerald-700">
            <CheckCircle2 size={15} /> {resumo.total} linha(s) adicionada(s) ao calendário "{calendario.nome}".
          </p>
          <button onClick={onCancelar} className="rounded-lg border border-stone-300 px-3.5 py-2 text-sm text-stone-600 hover:bg-stone-50">Fechar</button>
        </div>
      )}
    </SectionCard>
  );
}

function CalendariosPanel({ calendarios, cicloMeta, onUpdateCalendario, onNovoCalendario, onUpdateCicloMeta }) {
  const [selecionadoId, setSelecionadoId] = useState(calendarios[0]?.id);
  const [novoAberto, setNovoAberto] = useState(false);
  const [novoNome, setNovoNome] = useState("");
  const [novoTipo, setNovoTipo] = useState("pedagogico");
  const [importarAberto, setImportarAberto] = useState(false);

  const calendario = calendarios.find((c) => c.id === selecionadoId) || calendarios[0];
  const encerrado = cicloMeta.statusCiclo === "encerrado";
  const update = (patch) => onUpdateCalendario(calendario.id, { ...calendario, ...patch });

  const addRow = (tipo) => {
    const id = `${tipo[0]}${Date.now()}`;
    const novo = { id, data: "2026-01-01", label: tipo === "pontes" ? "PONTE - " : "" };
    update({ [tipo]: [...calendario[tipo], novo] });
  };
  const updateRow = (tipo, id, campo, valor) => {
    update({ [tipo]: calendario[tipo].map((r) => (r.id === id ? { ...r, [campo]: valor } : r)) });
  };
  const removeRow = (tipo, id) => {
    update({ [tipo]: calendario[tipo].filter((r) => r.id !== id) });
  };

  const criarCalendario = () => {
    if (!novoNome.trim()) return;
    const id = `cal_${Date.now()}`;
    onNovoCalendario({ id, nome: novoNome.trim(), tipo: novoTipo, prazoPreenchimento: "", eventos: [], pontes: [], recesso: [] });
    setSelecionadoId(id);
    setNovoNome(""); setNovoAberto(false);
  };

  const importarLinhasCalendario = (linhas) => {
    const validas = linhas.filter((l) => l.data);
    const patch = { eventos: [...calendario.eventos], pontes: [...calendario.pontes], recesso: [...calendario.recesso] };
    validas.forEach((l) => {
      const item = { id: l.id, data: l.data, label: l.label };
      if (l.lista === "eventos" && calendario.tipo === "pedagogico" && l.segmento) item.segmentos = [l.segmento];
      patch[l.lista].push(item);
    });
    update(patch);
  };

  const toggleSegmento = (id, seg) => {
    update({
      eventos: calendario.eventos.map((r) => {
        if (r.id !== id) return r;
        const atuais = r.segmentos || [];
        const novos = atuais.includes(seg) ? atuais.filter((s) => s !== seg) : [...atuais, seg];
        return { ...r, segmentos: novos };
      }),
    });
  };

  const Tabela = ({ tipo, titulo, placeholder }) => {
    const mostrarSegmentos = tipo === "eventos" && calendario.tipo === "pedagogico";
    return (
    <SectionCard
      title={titulo}
      icon={Calendar}
      right={
        !encerrado && (
          <button onClick={() => addRow(tipo)} className="flex items-center gap-1 text-xs font-medium text-blue-800 hover:underline">
            <Plus size={13} /> Adicionar
          </button>
        )
      }
    >
      {mostrarSegmentos && (
        <p className="mb-2 text-xs text-stone-400">Marque os segmentos aos quais cada atividade se aplica. Sem marcar nenhum = vale para todos os segmentos.</p>
      )}
      <table className="w-full text-sm">
        <thead>
          <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
            <th className="pb-2 font-medium">Data</th>
            <th className="pb-2 font-medium">Descrição</th>
            {mostrarSegmentos && <th className="pb-2 font-medium">Segmentos</th>}
            <th className="pb-2 w-8" />
          </tr>
        </thead>
        <tbody className="divide-y divide-stone-100">
          {calendario[tipo].map((r) => (
            <tr key={r.id}>
              <td className="py-1.5 pr-3">
                <DateTextInput
                  value={r.data || ""}
                  disabled={encerrado}
                  onChange={(iso) => updateRow(tipo, r.id, "data", iso)}
                />
              </td>
              <td className="py-1.5 pr-3">
                <input
                  type="text"
                  value={r.label}
                  disabled={encerrado}
                  placeholder={placeholder}
                  onChange={(e) => updateRow(tipo, r.id, "label", e.target.value)}
                  className="w-full rounded-md border border-stone-300 px-2 py-1 text-sm disabled:bg-stone-50"
                />
              </td>
              {mostrarSegmentos && (
                <td className="py-1.5 pr-3">
                  <div className="flex flex-wrap gap-1">
                    {Object.entries(SEGMENTOS).map(([k, label]) => {
                      const ativo = (r.segmentos || []).includes(k);
                      return (
                        <button
                          key={k}
                          type="button"
                          disabled={encerrado}
                          onClick={() => toggleSegmento(r.id, k)}
                          className={`rounded-full border px-2 py-0.5 text-[11px] font-medium ${
                            ativo ? "border-violet-400 bg-violet-100 text-violet-700" : "border-stone-200 bg-white text-stone-400"
                          }`}
                        >
                          {label}
                        </button>
                      );
                    })}
                  </div>
                </td>
              )}
              <td className="py-1.5 text-right">
                {!encerrado && (
                  <button onClick={() => removeRow(tipo, r.id)} className="text-stone-300 hover:text-rose-500">
                    <X size={15} />
                  </button>
                )}
              </td>
            </tr>
          ))}
          {calendario[tipo].length === 0 && (
            <tr><td colSpan={mostrarSegmentos ? 4 : 3} className="py-3 text-center text-stone-400">Nenhum item ainda.</td></tr>
          )}
        </tbody>
      </table>
    </SectionCard>
    );
  };

  if (!calendario) return null;

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="font-serif text-xl font-semibold text-stone-800">Calendários — ciclo {cicloMeta.ano}</h2>
          <p className="text-sm text-stone-500">Cada gestor é vinculado a um calendário (aba "Gestores"). Editado aqui, atualiza todos os colaboradores daquele calendário automaticamente.</p>
        </div>
        <button
          onClick={() => onUpdateCicloMeta({ ...cicloMeta, statusCiclo: encerrado ? "aberto" : "encerrado" })}
          className={`flex items-center gap-1.5 rounded-lg px-3.5 py-2 text-sm font-medium ${
            encerrado ? "border border-stone-300 bg-white text-stone-700 hover:bg-stone-50" : "bg-rose-700 text-white hover:bg-rose-800"
          }`}
        >
          <Lock size={14} /> {encerrado ? "Reabrir ciclo" : "Encerrar ciclo"}
        </button>
      </div>

      {encerrado && (
        <div className="flex items-center gap-2 rounded-xl border border-rose-200 bg-rose-50 p-3 text-sm text-rose-800">
          <Lock size={15} />
          Este ciclo está encerrado — nenhum calendário ou colaborador pode ser editado até ser reaberto pelo DP.
        </div>
      )}

      {/* Seletor de calendário */}
      <div className="flex flex-wrap items-center gap-2">
        {calendarios.map((c) => {
          const tipoInfo = TIPOS_GESTOR[c.tipo] || {};
          const ativo = c.id === selecionadoId;
          return (
            <button
              key={c.id}
              onClick={() => setSelecionadoId(c.id)}
              className={`flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-sm font-medium ${
                ativo ? "border-blue-800 bg-blue-900 text-white" : "border-stone-300 bg-white text-stone-600 hover:bg-stone-50"
              }`}
            >
              {c.nome}
              <span className={`rounded-full px-1.5 py-0.5 text-[10px] ${ativo ? "bg-white/20" : `${tipoInfo.bg} ${tipoInfo.color}`}`}>
                {tipoInfo.label}
              </span>
            </button>
          );
        })}
        {!encerrado && !novoAberto && (
          <button onClick={() => setNovoAberto(true)} className="flex items-center gap-1 rounded-lg border border-dashed border-stone-300 px-3 py-1.5 text-sm text-stone-500 hover:border-blue-700 hover:text-blue-800">
            <Plus size={14} /> Novo calendário
          </button>
        )}
        {!encerrado && (
          <button
            onClick={() => setImportarAberto(!importarAberto)}
            className="ml-auto flex items-center gap-1.5 rounded-lg border border-stone-300 bg-white px-3 py-1.5 text-sm font-medium text-stone-700 hover:bg-stone-50"
          >
            <Upload size={14} /> Importar planilha
          </button>
        )}
      </div>

      {importarAberto && (
        <ImportarCalendarioPlanilha
          calendario={calendario}
          onImportar={importarLinhasCalendario}
          onCancelar={() => setImportarAberto(false)}
        />
      )}

      {novoAberto && (
        <div className="flex flex-wrap items-end gap-3 rounded-xl border border-stone-200 bg-white p-4">
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Nome do calendário</label>
            <input type="text" value={novoNome} onChange={(e) => setNovoNome(e.target.value)} placeholder="Ex: Calendário Pedagógico — Fundamental 2"
              className="rounded-lg border border-stone-300 px-3 py-1.5 text-sm" />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Vertente</label>
            <select value={novoTipo} onChange={(e) => setNovoTipo(e.target.value)} className="rounded-lg border border-stone-300 px-3 py-1.5 text-sm">
              <option value="pedagogico">Pedagógico</option>
              <option value="administrativo">Administrativo</option>
            </select>
          </div>
          <button onClick={criarCalendario} className="rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800">Criar</button>
          <button onClick={() => setNovoAberto(false)} className="rounded-lg border border-stone-300 px-3.5 py-2 text-sm text-stone-600 hover:bg-stone-50">Cancelar</button>
        </div>
      )}

      <div>
        <label className="mb-1 block text-xs font-medium text-stone-500">Prazo de preenchimento — {calendario.nome}</label>
        <input
          type="date"
          value={calendario.prazoPreenchimento || ""}
          disabled={encerrado}
          onChange={(e) => update({ prazoPreenchimento: e.target.value })}
          className="rounded-lg border border-stone-300 px-3 py-1.5 text-sm disabled:bg-stone-50"
        />
      </div>

      <Tabela tipo="eventos" titulo="Período de compensação (eventos)" placeholder="Ex: Feira do Livro" />
      <Tabela tipo="pontes" titulo="Pontes e feriados a compensar" placeholder="Ex: PONTE - Nome do feriado" />
      <Tabela tipo="recesso" titulo="Recesso escolar" placeholder="Ex: Recesso escolar" />
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tela: histórico completo de alterações (RH)
// ---------------------------------------------------------------------------
function HistoricoPanel({ historico, colaboradores }) {
  const [filtroColab, setFiltroColab] = useState("todos");
  const nomeDe = (id) => colaboradores.find((c) => c.id === id)?.nome || "—";
  const lista = (historico || [])
    .filter((h) => filtroColab === "todos" || h.colaboradorId === filtroColab)
    .slice()
    .reverse();

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="font-serif text-xl font-semibold text-stone-800">Histórico de alterações</h2>
          <p className="text-sm text-stone-500">Toda edição de horário, horas, status e assinatura fica registrada aqui — quem alterou, quando, e o valor anterior.</p>
        </div>
        <select
          value={filtroColab}
          onChange={(e) => setFiltroColab(e.target.value)}
          className="rounded-lg border border-stone-300 bg-white px-3 py-1.5 text-sm"
        >
          <option value="todos">Todos os colaboradores</option>
          {colaboradores.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
        </select>
      </div>

      <div className="overflow-hidden rounded-xl border border-stone-200 bg-white shadow-sm">
        <table className="w-full text-sm">
          <thead className="bg-stone-50 text-left text-xs uppercase tracking-wide text-stone-400">
            <tr>
              <th className="px-5 py-3 font-medium">Quando</th>
              <th className="px-5 py-3 font-medium">Quem</th>
              <th className="px-5 py-3 font-medium">Colaborador</th>
              <th className="px-5 py-3 font-medium">Campo</th>
              <th className="px-5 py-3 font-medium">De</th>
              <th className="px-5 py-3 font-medium">Para</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {lista.slice(0, 200).map((h) => (
              <tr key={h.id}>
                <td className="px-5 py-2.5 whitespace-nowrap text-stone-400">{fmtDateTime(h.timestamp)}</td>
                <td className="px-5 py-2.5 text-stone-600">{h.usuario}</td>
                <td className="px-5 py-2.5 font-medium text-stone-800">{h.colaboradorNome || nomeDe(h.colaboradorId)}</td>
                <td className="px-5 py-2.5 text-stone-700">{h.campo}</td>
                <td className="px-5 py-2.5 font-mono text-rose-600">{h.de}</td>
                <td className="px-5 py-2.5 font-mono text-emerald-700">{h.para}</td>
              </tr>
            ))}
            {lista.length === 0 && (
              <tr><td colSpan={6} className="px-5 py-8 text-center text-stone-400">Nenhuma alteração registrada ainda.</td></tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Tela: login (RH / Diretoria / cada gestor com login próprio)
// ---------------------------------------------------------------------------
function LoginScreen({ gestores, diretores, onLogin }) {
  const [login, setLogin] = useState("");
  const [senha, setSenha] = useState("");
  const [erro, setErro] = useState(false);

  const tentar = () => {
    const l = login.trim().toLowerCase();
    if (l === CONTA_RH.login && senha === CONTA_RH.senha) return onLogin({ tipo: "rh", nome: "DP" });
    const gestor = gestores.find((g) => g.login === l && g.senha === senha);
    if (gestor) return onLogin({ tipo: "gestor", id: gestor.id, nome: gestor.nome });
    const diretor = diretores.find((d) => d.login === l && d.senha === senha);
    if (diretor) return onLogin({ tipo: "diretoria", id: diretor.id, nome: diretor.nome, papel: diretor.papel });
    setErro(true);
  };

  return (
    <div className="flex min-h-screen items-center justify-center bg-stone-50 px-4" style={{ fontFamily: "Inter, system-ui, sans-serif" }}>
      <div className="w-full max-w-sm rounded-xl border border-stone-200 bg-white p-7 shadow-sm">
        <div className="mx-auto mb-3 flex h-11 w-11 items-center justify-center rounded-full bg-blue-900 text-white">
          <Building2 size={19} />
        </div>
        <h1 className="text-center font-serif text-lg font-semibold text-stone-800">Acordo de Compensação de Horas</h1>
        <p className="mb-5 text-center text-xs text-stone-400">Associação Colégio Espanhol de São Paulo — protótipo</p>

        <label className="mb-1 block text-xs font-medium text-stone-500">Login</label>
        <input
          type="text"
          value={login}
          onChange={(e) => { setLogin(e.target.value); setErro(false); }}
          placeholder="nome.sobrenome"
          className={`mb-3 w-full rounded-lg border px-3 py-2 text-sm focus:outline-none ${erro ? "border-rose-400" : "border-stone-300 focus:border-blue-700"}`}
        />
        <label className="mb-1 block text-xs font-medium text-stone-500">Senha</label>
        <input
          type="password"
          value={senha}
          onChange={(e) => { setSenha(e.target.value); setErro(false); }}
          onKeyDown={(e) => e.key === "Enter" && tentar()}
          className={`mb-1 w-full rounded-lg border px-3 py-2 text-sm focus:outline-none ${erro ? "border-rose-400" : "border-stone-300 focus:border-blue-700"}`}
        />
        {erro && <p className="mb-2 text-xs text-rose-600">Login ou senha incorretos.</p>}

        <button
          onClick={tentar}
          className="mt-3 flex w-full items-center justify-center gap-1.5 rounded-lg bg-blue-900 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800"
        >
          <KeyRound size={15} /> Entrar
        </button>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Painel: cadastro de gestores (DP)
// ---------------------------------------------------------------------------
function GestoresPanel({ gestores, calendarios, onAdd, onResetSenha, onUpdateVinculo, onExcluir }) {
  const [nome, setNome] = useState("");
  const [login, setLoginVal] = useState("");
  const [senha, setSenhaVal] = useState("");
  const [tipo, setTipo] = useState("pedagogico");
  const [calendarioId, setCalendarioId] = useState(calendarios[0]?.id || "");
  const [erro, setErro] = useState("");

  const sugerirLogin = (n) => n.trim().toLowerCase().split(/\s+/).slice(0, 2).join(".").normalize("NFD").replace(/[\u0300-\u036f]/g, "");

  const adicionar = () => {
    if (!nome.trim() || !login.trim() || !senha.trim() || !calendarioId) { setErro("Preencha nome, login, senha e o calendário vinculado."); return; }
    if (gestores.some((g) => g.login === login.trim().toLowerCase())) { setErro("Já existe um gestor com esse login."); return; }
    onAdd({ id: `g${Date.now()}`, nome: nome.trim(), login: login.trim().toLowerCase(), senha: senha.trim(), tipo, calendarioId });
    setNome(""); setLoginVal(""); setSenhaVal(""); setErro("");
  };

  return (
    <div className="space-y-5">
      <div>
        <h2 className="font-serif text-xl font-semibold text-stone-800">Gestores</h2>
        <p className="text-sm text-stone-500">Cada gestor(a) só vê e edita os colaboradores atribuídos a ele, e usa o calendário vinculado aqui (pedagógico, administrativo, ou outro criado na aba Calendários).</p>
      </div>

      <SectionCard title="Cadastrar novo(a) gestor(a)" icon={Users}>
        <div className="grid gap-3 sm:grid-cols-3">
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Nome</label>
            <input
              type="text" value={nome}
              onChange={(e) => { setNome(e.target.value); if (!login) setLoginVal(sugerirLogin(e.target.value)); }}
              placeholder="Nome completo"
              className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm focus:border-blue-700 focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Login</label>
            <input
              type="text" value={login} onChange={(e) => setLoginVal(e.target.value)}
              placeholder="nome.sobrenome"
              className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm font-mono focus:border-blue-700 focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Senha inicial</label>
            <input
              type="text" value={senha} onChange={(e) => setSenhaVal(e.target.value)}
              placeholder="Escolha uma senha"
              className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm font-mono focus:border-blue-700 focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Vertente</label>
            <select value={tipo} onChange={(e) => setTipo(e.target.value)} className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm">
              <option value="pedagogico">Pedagógico</option>
              <option value="administrativo">Administrativo</option>
            </select>
          </div>
          <div className="sm:col-span-2">
            <label className="mb-1 block text-xs font-medium text-stone-500">Calendário vinculado</label>
            <select value={calendarioId} onChange={(e) => setCalendarioId(e.target.value)} className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm">
              {calendarios.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
            </select>
          </div>
        </div>
        {erro && <p className="mt-2 text-xs text-rose-600">{erro}</p>}
        <button
          onClick={adicionar}
          className="mt-3 flex items-center gap-1.5 rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800"
        >
          <Plus size={15} /> Cadastrar gestor(a)
        </button>
      </SectionCard>

      <div className="overflow-hidden rounded-xl border border-stone-200 bg-white shadow-sm">
        <table className="w-full text-sm">
          <thead className="bg-stone-50 text-left text-xs uppercase tracking-wide text-stone-400">
            <tr>
              <th className="px-5 py-3 font-medium">Nome</th>
              <th className="px-5 py-3 font-medium">Login</th>
              <th className="px-5 py-3 font-medium">Senha</th>
              <th className="px-5 py-3 font-medium">Vertente</th>
              <th className="px-5 py-3 font-medium">Calendário vinculado</th>
              <th className="px-5 py-3" />
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {gestores.map((g) => {
              const tipoInfo = TIPOS_GESTOR[g.tipo] || {};
              return (
                <tr key={g.id}>
                  <td className="px-5 py-3 font-medium text-stone-800">{g.nome}</td>
                  <td className="px-5 py-3 font-mono text-stone-600">{g.login}</td>
                  <td className="px-5 py-3 font-mono text-stone-400">{g.senha}</td>
                  <td className="px-5 py-3">
                    <select
                      value={g.tipo || "pedagogico"}
                      onChange={(e) => onUpdateVinculo(g.id, { tipo: e.target.value })}
                      className={`rounded-full border-0 px-2 py-1 text-xs font-medium ${tipoInfo.bg || "bg-stone-100"} ${tipoInfo.color || "text-stone-500"}`}
                    >
                      <option value="pedagogico">Pedagógico</option>
                      <option value="administrativo">Administrativo</option>
                    </select>
                  </td>
                  <td className="px-5 py-3">
                    <select
                      value={g.calendarioId || ""}
                      onChange={(e) => onUpdateVinculo(g.id, { calendarioId: e.target.value })}
                      className="rounded-md border border-stone-300 px-2 py-1 text-xs"
                    >
                      {calendarios.map((c) => <option key={c.id} value={c.id}>{c.nome}</option>)}
                    </select>
                  </td>
                  <td className="px-5 py-3 text-right">
                    <button
                      onClick={() => {
                        const nova = window.prompt(`Nova senha para ${g.nome}:`, g.senha);
                        if (nova) onResetSenha(g.id, nova);
                      }}
                      className="text-xs font-medium text-blue-800 hover:underline"
                    >
                      Redefinir senha
                    </button>
                    <button
                      onClick={() => {
                        if (!window.confirm(`Excluir o(a) gestor(a) ${g.nome}?`)) return;
                        const resultado = onExcluir(g.id);
                        if (resultado && !resultado.ok) window.alert(resultado.motivo);
                      }}
                      className="ml-3 text-xs font-medium text-rose-600 hover:underline"
                    >
                      Excluir
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Painel: cadastro de diretores (RH)
// ---------------------------------------------------------------------------
function DiretoresPanel({ diretores, onAdd, onResetSenha, onUpdatePapel }) {
  const [nome, setNome] = useState("");
  const [login, setLoginVal] = useState("");
  const [senha, setSenhaVal] = useState("");
  const [papel, setPapel] = useState("administrativo");
  const [erro, setErro] = useState("");

  const sugerirLogin = (n) => n.trim().toLowerCase().split(/\s+/).slice(0, 2).join(".").normalize("NFD").replace(/[\u0300-\u036f]/g, "");

  const adicionar = () => {
    if (!nome.trim() || !login.trim() || !senha.trim()) { setErro("Preencha nome, login e senha."); return; }
    if (diretores.some((d) => d.login === login.trim().toLowerCase())) { setErro("Já existe um diretor(a) com esse login."); return; }
    onAdd({ id: `d${Date.now()}`, nome: nome.trim(), login: login.trim().toLowerCase(), senha: senha.trim(), papel });
    setNome(""); setLoginVal(""); setSenhaVal(""); setErro("");
  };

  return (
    <div className="space-y-5">
      <div>
        <h2 className="font-serif text-xl font-semibold text-stone-800">Diretoria</h2>
        <p className="text-sm text-stone-500">
          O(a) Diretor(a) Geral assina os acordos das duas vertentes. Diretor(a) Administrativo(a) e Diretor(a) Pedagógico(a) assinam
          só os acordos da própria vertente. Cada acordo precisa da assinatura do(a) geral + do(a) responsável pela vertente dele.
        </p>
      </div>

      <SectionCard title="Cadastrar novo(a) diretor(a)" icon={ShieldCheck}>
        <div className="grid gap-3 sm:grid-cols-2">
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Nome</label>
            <input
              type="text" value={nome}
              onChange={(e) => { setNome(e.target.value); if (!login) setLoginVal(sugerirLogin(e.target.value)); }}
              placeholder="Nome completo"
              className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm focus:border-blue-700 focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Login</label>
            <input
              type="text" value={login} onChange={(e) => setLoginVal(e.target.value)}
              placeholder="nome.sobrenome"
              className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm font-mono focus:border-blue-700 focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Senha inicial</label>
            <input
              type="text" value={senha} onChange={(e) => setSenhaVal(e.target.value)}
              placeholder="Escolha uma senha"
              className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm font-mono focus:border-blue-700 focus:outline-none"
            />
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-stone-500">Responsabilidade</label>
            <select value={papel} onChange={(e) => setPapel(e.target.value)} className="w-full rounded-lg border border-stone-300 px-3 py-2 text-sm">
              <option value="geral">Geral — assina as duas vertentes</option>
              <option value="administrativo">Administrativo — assina só essa vertente</option>
              <option value="pedagogico">Pedagógico — assina só essa vertente</option>
            </select>
          </div>
        </div>
        {erro && <p className="mt-2 text-xs text-rose-600">{erro}</p>}
        <button
          onClick={adicionar}
          className="mt-3 flex items-center gap-1.5 rounded-lg bg-blue-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-800"
        >
          <Plus size={15} /> Cadastrar diretor(a)
        </button>
      </SectionCard>

      <div className="overflow-hidden rounded-xl border border-stone-200 bg-white shadow-sm">
        <table className="w-full text-sm">
          <thead className="bg-stone-50 text-left text-xs uppercase tracking-wide text-stone-400">
            <tr>
              <th className="px-5 py-3 font-medium">Nome</th>
              <th className="px-5 py-3 font-medium">Login</th>
              <th className="px-5 py-3 font-medium">Senha</th>
              <th className="px-5 py-3 font-medium">Responsabilidade</th>
              <th className="px-5 py-3" />
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {diretores.map((d) => (
              <tr key={d.id}>
                <td className="px-5 py-3 font-medium text-stone-800">{d.nome}</td>
                <td className="px-5 py-3 font-mono text-stone-600">{d.login}</td>
                <td className="px-5 py-3 font-mono text-stone-400">{d.senha}</td>
                <td className="px-5 py-3">
                  <select
                    value={d.papel}
                    onChange={(e) => onUpdatePapel(d.id, e.target.value)}
                    className="rounded-full border-0 bg-stone-100 px-2 py-1 text-xs font-medium text-stone-600"
                  >
                    <option value="geral">Geral</option>
                    <option value="administrativo">Administrativo</option>
                    <option value="pedagogico">Pedagógico</option>
                  </select>
                </td>
                <td className="px-5 py-3 text-right">
                  <button
                    onClick={() => {
                      const nova = window.prompt(`Nova senha para ${d.nome}:`, d.senha);
                      if (nova) onResetSenha(d.id, nova);
                    }}
                    className="text-xs font-medium text-blue-800 hover:underline"
                  >
                    Redefinir senha
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Painel: checklist de abertura do ciclo (RH)
// ---------------------------------------------------------------------------
function ChecklistPanel({ cicloMeta, onUpdate }) {
  const toggle = (id) => {
    onUpdate({ ...cicloMeta, checklist: cicloMeta.checklist.map((c) => (c.id === id ? { ...c, done: !c.done } : c)) });
  };
  const total = cicloMeta.checklist.length;
  const feitos = cicloMeta.checklist.filter((c) => c.done).length;
  return (
    <div className="space-y-5">
      <div>
        <h2 className="font-serif text-xl font-semibold text-stone-800">Checklist de abertura do ciclo</h2>
        <p className="text-sm text-stone-500">{feitos} de {total} etapas concluídas.</p>
      </div>
      <div className="h-2 w-full overflow-hidden rounded-full bg-stone-200">
        <div className="h-full rounded-full bg-emerald-600 transition-all" style={{ width: `${(feitos / total) * 100}%` }} />
      </div>
      <div className="divide-y divide-stone-100 overflow-hidden rounded-xl border border-stone-200 bg-white shadow-sm">
        {cicloMeta.checklist.map((c) => (
          <button
            key={c.id}
            onClick={() => toggle(c.id)}
            className="flex w-full items-center gap-3 px-5 py-3.5 text-left hover:bg-stone-50"
          >
            {c.done ? <CheckCircle2 size={18} className="flex-shrink-0 text-emerald-600" /> : <Circle size={18} className="flex-shrink-0 text-stone-300" />}
            <span className={`text-sm ${c.done ? "text-stone-400 line-through" : "text-stone-700"}`}>{c.label}</span>
          </button>
        ))}
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Painel: pendências (atrasos) + notificações (RH)
// ---------------------------------------------------------------------------
function PendenciasPanel({ colaboradores, cicloMeta, calendarios, gestores, historico, onNotificar }) {
  const hoje = new Date();
  const diasAtraso = (c) => {
    if (c.status !== "rascunho") return 0;
    const cal = calendarioDoColaborador(c, gestores, calendarios, cicloMeta);
    if (!cal.prazoPreenchimento) return 0;
    const prazo = new Date(cal.prazoPreenchimento + "T00:00:00");
    const diff = Math.floor((hoje - prazo) / (1000 * 60 * 60 * 24));
    return diff > 0 ? diff : 0;
  };
  const atrasados = colaboradores.filter((c) => diasAtraso(c) > 0).sort((a, b) => diasAtraso(b) - diasAtraso(a));
  const emRevisaoHaTempo = colaboradores.filter((c) => c.status === "em_revisao");

  return (
    <div className="space-y-5">
      <div>
        <h2 className="font-serif text-xl font-semibold text-stone-800">Pendências e notificações</h2>
        <div className="mt-1 flex flex-wrap gap-x-4 gap-y-1 text-sm text-stone-500">
          {calendarios.map((cal) => (
            <span key={cal.id}>
              Prazo — {cal.nome}: <span className="font-medium text-stone-700">{cal.prazoPreenchimento ? fmtDate(cal.prazoPreenchimento) : "não definido"}</span>
            </span>
          ))}
        </div>
      </div>

      <SectionCard title={`Colaboradores atrasados (${atrasados.length})`} icon={AlertCircle}>
        {atrasados.length === 0 ? (
          <p className="text-sm text-stone-400">Ninguém em atraso — tudo dentro do prazo.</p>
        ) : (
          <table className="w-full text-sm">
            <thead>
              <tr className="text-left text-xs uppercase tracking-wide text-stone-400">
                <th className="pb-2 font-medium">Colaborador</th>
                <th className="pb-2 font-medium">Gestor(a)</th>
                <th className="pb-2 font-medium">Calendário</th>
                <th className="pb-2 font-medium">Dias em atraso</th>
                <th className="pb-2" />
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {atrasados.map((c) => (
                <tr key={c.id}>
                  <td className="py-2 font-medium text-stone-800">{c.nome}</td>
                  <td className="py-2 text-stone-500">{gestores.find((g) => g.id === c.gestorId)?.nome}</td>
                  <td className="py-2 text-stone-500">{calendarioDoColaborador(c, gestores, calendarios, cicloMeta).nome}</td>
                  <td className="py-2 font-mono text-rose-600">{diasAtraso(c)} dia(s)</td>
                  <td className="py-2 text-right">
                    <button
                      onClick={() => onNotificar(c.id, c.nome)}
                      className="text-xs font-medium text-blue-800 hover:underline"
                    >
                      Simular notificação
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </SectionCard>

      <SectionCard title={`Em revisão pelo DP (${emRevisaoHaTempo.length})`} icon={Clock}>
        {emRevisaoHaTempo.length === 0 ? (
          <p className="text-sm text-stone-400">Nada aguardando revisão no momento.</p>
        ) : (
          <ul className="space-y-1.5 text-sm">
            {emRevisaoHaTempo.map((c) => (
              <li key={c.id} className="flex items-center justify-between">
                <span className="text-stone-700">{c.nome} — {gestores.find((g) => g.id === c.gestorId)?.nome}</span>
                <StatusPill status={c.status} />
              </li>
            ))}
          </ul>
        )}
      </SectionCard>

      <p className="text-xs text-stone-400">
        "Simular notificação" registra o envio no histórico — em produção dispararia um e-mail de verdade (ex: via Power Automate ou o provedor de e-mail da escola).
      </p>
    </div>
  );
}

// ---------------------------------------------------------------------------
// App principal
// ---------------------------------------------------------------------------
export default function App() {
  const [loading, setLoading] = useState(true);
  const [session, setSession] = useState(null); // { tipo: 'rh'|'diretoria'|'gestor', id?, nome }
  const [cicloMeta, setCicloMeta] = useState(SEED_CICLO_META);
  const [calendarios, setCalendarios] = useState(DEFAULT_CALENDARIOS);
  const [colaboradores, setColaboradores] = useState(SEED_COLABORADORES);
  const [gestores, setGestores] = useState(DEFAULT_GESTORES);
  const [diretores, setDiretores] = useState(DEFAULT_DIRETORES);
  const [historico, setHistorico] = useState([]);
  const [selecionado, setSelecionado] = useState(null);
  const [tab, setTab] = useState("lista");

  // Persistência de verdade via Supabase (todo mundo que abrir o site vê os mesmos dados)
  useEffect(() => {
    (async () => {
      try {
        const savedCicloMeta = await storage.get("ciclo_meta", true);
        const savedCalendarios = await storage.get("calendarios", true);
        const savedColabs = await storage.get("colaboradores", true);
        const savedHist = await storage.get("historico", true);
        const savedGestores = await storage.get("gestores", true);
        const savedDiretores = await storage.get("diretores", true);
        if (savedCicloMeta?.value) setCicloMeta(JSON.parse(savedCicloMeta.value));
        if (savedCalendarios?.value) setCalendarios(JSON.parse(savedCalendarios.value));
        if (savedColabs?.value) setColaboradores(JSON.parse(savedColabs.value));
        if (savedHist?.value) setHistorico(JSON.parse(savedHist.value));
        if (savedGestores?.value) setGestores(JSON.parse(savedGestores.value));
        if (savedDiretores?.value) setDiretores(JSON.parse(savedDiretores.value));
      } catch (e) {
        // primeira execução: sem dados salvos ainda
      } finally {
        setLoading(false);
      }
    })();
  }, []);

  const persistCicloMeta = useCallback(async (novo) => {
    setCicloMeta(novo);
    try { await storage.set("ciclo_meta", JSON.stringify(novo), true); } catch (e) {}
  }, []);
  const persistCalendarios = useCallback(async (novos) => {
    setCalendarios(novos);
    try { await storage.set("calendarios", JSON.stringify(novos), true); } catch (e) {}
  }, []);
  const persistColaboradores = useCallback(async (novos) => {
    setColaboradores(novos);
    try { await storage.set("colaboradores", JSON.stringify(novos), true); } catch (e) {}
  }, []);
  const persistHistorico = useCallback(async (novo) => {
    setHistorico(novo);
    try { await storage.set("historico", JSON.stringify(novo), true); } catch (e) {}
  }, []);
  const persistGestores = useCallback(async (novos) => {
    setGestores(novos);
    try { await storage.set("gestores", JSON.stringify(novos), true); } catch (e) {}
  }, []);
  const persistDiretores = useCallback(async (novos) => {
    setDiretores(novos);
    try { await storage.set("diretores", JSON.stringify(novos), true); } catch (e) {}
  }, []);

  const usuarioAtual = session?.nome || "—";

  const logAtual = (colaboradorId, colaboradorNome, campo, de, para) => {
    persistHistorico([...historico, {
      id: `h${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      timestamp: new Date().toISOString(),
      usuario: usuarioAtual, colaboradorId, colaboradorNome, campo, de, para,
    }]);
  };

  const updateColaborador = (novo) => {
    const antigo = colaboradores.find((c) => c.id === novo.id);
    const mudancas = diffColaborador(antigo, novo);
    if (mudancas.length > 0) {
      const agora = new Date().toISOString();
      const novasEntradas = mudancas.map((m, i) => ({
        id: `h${Date.now()}_${i}`,
        timestamp: agora,
        usuario: usuarioAtual,
        colaboradorId: novo.id,
        colaboradorNome: novo.nome,
        ...m,
      }));
      persistHistorico([...historico, ...novasEntradas]);
    }
    persistColaboradores(colaboradores.map((c) => (c.id === novo.id ? novo : c)));
  };
  const mudarStatus = (colaborador, novoStatus, extra = {}) => {
    updateColaborador({ ...colaborador, status: novoStatus, ...extra });
  };
  const novoColaborador = (gestorId) => {
    const id = `c${Date.now()}`;
    const novo = {
      id, gestorId, re: "", nome: "Novo(a) colaborador(a)", orientadora: "",
      status: "rascunho", eventHours: {}, horarioAtual: emptySchedule(), horarioAnoAnterior: emptySchedule(),
    };
    persistColaboradores([...colaboradores, novo]);
    setSelecionado(id);
  };
  const novoColaboradorRH = ({ nome, re, cargo, gestorId, orientadora, segmento }) => {
    const id = `c${Date.now()}`;
    const novo = {
      id, gestorId, re, nome, cargo, orientadora, segmento: segmento || "",
      status: "rascunho", eventHours: {}, horarioAtual: emptySchedule(), horarioAnoAnterior: emptySchedule(),
    };
    persistColaboradores([...colaboradores, novo]);
    logAtual(id, nome, "Colaborador(a) cadastrado(a)", "—", `RE ${re} · ${cargo || "sem cargo"} · gestor(a) ${orientadora}`);
  };
  const importarColaboradores = (grupos) => {
    if (grupos.length === 0) return;
    const novos = grupos.map((g, i) => {
      const gestor = gestores.find((x) => x.id === g.gestorId);
      return {
        id: `c${Date.now()}_${i}`,
        gestorId: g.gestorId,
        re: g.re,
        nome: g.nome,
        cargo: g.cargo,
        orientadora: gestor?.nome || g.gestorTexto,
        segmento: g.segmento || "",
        status: "rascunho",
        eventHours: {},
        horarioAtual: g.horarioAtual,
        horarioAnoAnterior: emptySchedule(),
      };
    });
    persistColaboradores([...colaboradores, ...novos]);
    novos.forEach((c) => logAtual(c.id, c.nome, "Colaborador(a) importado(a) via planilha", "—", `RE ${c.re} · ${c.cargo || "sem cargo"} · gestor(a) ${c.orientadora}`));
  };
  const notificar = (colaboradorId, colaboradorNome) => {
    logAtual(colaboradorId, colaboradorNome, "Notificação", "—", "E-mail simulado enviado ao(à) gestor(a)");
  };
  const excluirColaborador = (id, nome) => {
    persistColaboradores(colaboradores.filter((c) => c.id !== id));
    logAtual(id, nome, "Colaborador(a) excluído(a)", nome, "—");
    setSelecionado(null);
  };
  const excluirGestor = (id) => {
    const gestor = gestores.find((g) => g.id === id);
    if (!gestor) return { ok: false, motivo: "Gestor(a) não encontrado(a)." };
    const vinculados = colaboradores.filter((c) => c.gestorId === id);
    if (vinculados.length > 0) {
      return { ok: false, motivo: `Este gestor(a) ainda tem ${vinculados.length} colaborador(es) vinculado(s). Exclua ou realoque esses colaboradores antes de remover o(a) gestor(a).` };
    }
    persistGestores(gestores.filter((g) => g.id !== id));
    logAtual(null, `Gestor(a): ${gestor.nome}`, "Gestor(a) excluído(a)", gestor.nome, "—");
    return { ok: true };
  };
  const addGestor = (g) => persistGestores([...gestores, g]);
  const resetSenhaGestor = (id, novaSenha) => persistGestores(gestores.map((g) => (g.id === id ? { ...g, senha: novaSenha } : g)));
  const atualizarVinculoGestor = (id, patch) => persistGestores(gestores.map((g) => (g.id === id ? { ...g, ...patch } : g)));
  const addDiretor = (d) => persistDiretores([...diretores, d]);
  const resetSenhaDiretor = (id, novaSenha) => persistDiretores(diretores.map((d) => (d.id === id ? { ...d, senha: novaSenha } : d)));
  const atualizarPapelDiretor = (id, papel) => persistDiretores(diretores.map((d) => (d.id === id ? { ...d, papel } : d)));
  const atualizarCalendario = (id, novoCal) => persistCalendarios(calendarios.map((c) => (c.id === id ? novoCal : c)));
  const criarCalendario = (novoCal) => persistCalendarios([...calendarios, novoCal]);
  const editarEventosGestor = (gestor, novosEventos) => {
    if (!gestor?.calendarioId) return;
    const cal = calendarios.find((c) => c.id === gestor.calendarioId);
    if (!cal) return;
    atualizarCalendario(cal.id, { ...cal, eventos: novosEventos });
    persistHistorico([...historico, {
      id: `h${Date.now()}`, timestamp: new Date().toISOString(), usuario: usuarioAtual,
      colaboradorId: null, colaboradorNome: `Calendário: ${cal.nome}`,
      campo: "Atividades do período de compensação", de: "—", para: `editado por ${gestor.nome}`,
    }]);
  };

  const colaboradorSelecionado = colaboradores.find((c) => c.id === selecionado);
  const cicloDoSelecionado = colaboradorSelecionado
    ? calendarioDoColaborador(colaboradorSelecionado, gestores, calendarios, cicloMeta)
    : null;

  if (loading) {
    return (
      <div className="flex h-full min-h-[400px] items-center justify-center text-stone-400">
        <Loader2 className="animate-spin" size={22} />
      </div>
    );
  }

  if (!session) {
    return <LoginScreen gestores={gestores} diretores={diretores} onLogin={setSession} />;
  }

  const tipo = session.tipo;
  const meuGestor = tipo === "gestor" ? gestores.find((g) => g.id === session.id) : null;
  const meuCiclo = meuGestor
    ? { ...(calendarios.find((c) => c.id === meuGestor.calendarioId) || calendarios[0]), ano: cicloMeta.ano, statusCiclo: cicloMeta.statusCiclo }
    : null;
  const RH_TABS = [
    ["overview", "Visão geral"],
    ["calendario", "Calendários"],
    ["checklist", "Checklist"],
    ["pendencias", "Pendências"],
    ["gestores", "Gestores"],
    ["diretores", "Diretoria"],
    ["historico", "Histórico"],
  ];

  return (
    <div className="min-h-full bg-stone-50 font-sans text-stone-800" style={{ fontFamily: "Inter, system-ui, sans-serif" }}>
      <style>{`.font-serif { font-family: Georgia, 'Times New Roman', serif; }`}</style>

      {/* Top bar */}
      <div className="border-b border-stone-200 bg-white px-6 py-4 no-print">
        <div className="mx-auto flex max-w-5xl items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-900 text-white">
              <Building2 size={16} />
            </div>
            <div>
              <p className="font-serif text-[15px] font-semibold leading-tight text-stone-800">Acordo de Compensação de Horas</p>
              <p className="text-xs text-stone-400">Associação Colégio Espanhol de São Paulo — protótipo</p>
            </div>
          </div>
          <div className="flex items-center gap-3">
            {cicloMeta.statusCiclo === "encerrado" && (
              <span className="flex items-center gap-1 rounded-full bg-rose-100 px-2.5 py-1 text-xs font-medium text-rose-700">
                <Lock size={12} /> Ciclo encerrado
              </span>
            )}
            <span className="flex items-center gap-1.5 text-sm text-stone-600">
              <ShieldCheck size={15} className="text-emerald-600" />
              {usuarioAtual} <span className="text-stone-400">· {tipo === "rh" ? "DP" : tipo === "diretoria" ? PAPEL_DIRETOR[session.papel] || "Diretoria" : (TIPOS_GESTOR[meuGestor?.tipo]?.label || "Gestor(a)")}</span>
            </span>
            <button
              onClick={() => { setSession(null); setSelecionado(null); }}
              className="rounded-lg border border-stone-300 px-3 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50"
            >
              Sair
            </button>
          </div>
        </div>
      </div>

      <div className="mx-auto max-w-5xl px-6 py-6">
        {colaboradorSelecionado ? (
          <ColaboradorDetalhe
            colaborador={colaboradorSelecionado}
            ciclo={cicloDoSelecionado}
            onUpdate={updateColaborador}
            onVoltar={() => setSelecionado(null)}
            onMudarStatus={(novoStatus, extra) => mudarStatus(colaboradorSelecionado, novoStatus, extra)}
            readOnly={tipo === "diretoria"}
            podeAgirRH={tipo === "rh"}
            historico={historico}
            diretores={diretores}
            session={session}
            onExcluir={excluirColaborador}
          />
        ) : tipo === "rh" ? (
          <div>
            <div className="mb-5 flex flex-wrap gap-1 rounded-lg bg-stone-200/60 p-1 w-fit">
              {RH_TABS.map(([k, l]) => (
                <button
                  key={k}
                  onClick={() => setTab(k === "overview" ? "lista" : k)}
                  className={`rounded-md px-3.5 py-1.5 text-sm font-medium ${
                    (tab === "lista" && k === "overview") || tab === k ? "bg-white shadow-sm text-stone-800" : "text-stone-500"
                  }`}
                >
                  {l}
                </button>
              ))}
            </div>
            {tab === "calendario" ? (
              <CalendariosPanel
                calendarios={calendarios}
                cicloMeta={cicloMeta}
                onUpdateCalendario={atualizarCalendario}
                onNovoCalendario={criarCalendario}
                onUpdateCicloMeta={persistCicloMeta}
              />
            ) : tab === "checklist" ? (
              <ChecklistPanel cicloMeta={cicloMeta} onUpdate={persistCicloMeta} />
            ) : tab === "pendencias" ? (
              <PendenciasPanel colaboradores={colaboradores} cicloMeta={cicloMeta} calendarios={calendarios} gestores={gestores} historico={historico} onNotificar={notificar} />
            ) : tab === "gestores" ? (
              <GestoresPanel gestores={gestores} calendarios={calendarios} onAdd={addGestor} onResetSenha={resetSenhaGestor} onUpdateVinculo={atualizarVinculoGestor} onExcluir={excluirGestor} />
            ) : tab === "diretores" ? (
              <DiretoresPanel diretores={diretores} onAdd={addDiretor} onResetSenha={resetSenhaDiretor} onUpdatePapel={atualizarPapelDiretor} />
            ) : tab === "historico" ? (
              <HistoricoPanel historico={historico} colaboradores={colaboradores} />
            ) : (
              <RHOverview colaboradores={colaboradores} cicloMeta={cicloMeta} calendarios={calendarios} gestores={gestores} onSelect={setSelecionado} onCriarColaborador={novoColaboradorRH} onImportarColaboradores={importarColaboradores} />
            )}
          </div>
        ) : tipo === "diretoria" ? (
          <div className="space-y-4">
            <div>
              <h2 className="font-serif text-xl font-semibold text-stone-800">Pendentes de assinatura</h2>
              <p className="text-sm text-stone-500">
                {session.papel === "geral"
                  ? "Você assina como Diretor(a) Geral — vê os acordos das duas vertentes."
                  : `Você assina como ${PAPEL_DIRETOR[session.papel]} — vê só os acordos dessa vertente.`}
              </p>
            </div>
            <div className="overflow-hidden rounded-xl border border-stone-200 bg-white shadow-sm">
              <table className="w-full text-sm">
                <tbody className="divide-y divide-stone-100">
                  {colaboradores
                    .filter((c) => c.status === "aguardando")
                    .filter((c) => session.papel === "geral" || calendarioDoColaborador(c, gestores, calendarios, cicloMeta).tipo === session.papel)
                    .map((c) => {
                      const aprovacao = historico
                        .filter((h) => h.colaboradorId === c.id && h.campo === "Status" && h.para === statusLabel("aguardando"))
                        .slice(-1)[0];
                      return (
                        <tr key={c.id} onClick={() => setSelecionado(c.id)} className="cursor-pointer hover:bg-stone-50">
                          <td className="px-5 py-3 font-medium text-stone-800">{c.nome}</td>
                          <td className="px-5 py-3 text-stone-500">{gestores.find((g) => g.id === c.gestorId)?.nome}</td>
                          <td className="px-5 py-3">
                            {aprovacao ? (
                              <span className="flex items-center gap-1 text-xs text-emerald-700">
                                <ShieldCheck size={13} /> Aprovado pelo DP em {fmtDateTime(aprovacao.timestamp)}
                              </span>
                            ) : (
                              <span className="text-xs text-stone-400">—</span>
                            )}
                          </td>
                          <td className="px-5 py-3"><StatusPill status={c.status} /></td>
                          <td className="px-5 py-3 text-right text-stone-300"><ChevronRight size={16} /></td>
                        </tr>
                      );
                    })}
                  {colaboradores
                    .filter((c) => c.status === "aguardando")
                    .filter((c) => session.papel === "geral" || calendarioDoColaborador(c, gestores, calendarios, cicloMeta).tipo === session.papel).length === 0 && (
                    <tr><td colSpan={4} className="px-5 py-8 text-center text-stone-400">Nada pendente no momento.</td></tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        ) : (
          <GestorView
            gestorId={session.id}
            gestorNome={session.nome}
            colaboradores={colaboradores}
            ciclo={meuCiclo}
            onSelect={setSelecionado}
            onNovo={() => novoColaborador(session.id)}
            onEditarEventos={(novosEventos) => editarEventosGestor(meuGestor, novosEventos)}
          />
        )}
      </div>
    </div>
  );
}
