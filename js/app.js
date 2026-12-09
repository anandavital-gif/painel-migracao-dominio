/**
 * Painel de Controle — Migração TOTVS Protheus → Domínio Sistemas
 * Grupo Paraná
 *
 * Arquitetura (decisão de 23/07/2026): a fonte da verdade é uma planilha
 * Google Sheets ("Controle de Migração..."), publicada na web como CSV.
 * Este painel só LÊ essa planilha (fetch do CSV publicado) e renderiza
 * a visão executiva (semáforo, as 3 frentes, KPIs, riscos e fases) —
 * ele não escreve nada de volta.
 *
 * Escopo (09/12/2026): somente Contabilidade, Fiscal e Departamento
 * Pessoal. Onvio/Kolossus e o quadro de controle de fase por cliente
 * (Kanban/Tabela/detalhe) foram retirados para focar a leitura gerencial.
 *
 * Quem for mudar a fase de um cliente edita
 * direto na planilha (botão "Abrir planilha" no cabeçalho); o histórico
 * de alterações vira o Histórico de versões nativo do Google Sheets, não
 * um campo manual aqui.
 *
 * Sem frameworks, sem build step: só para abrir e funcionar.
 */
(() => {
  "use strict";

  // Precisam bater com FASES/DEPARTAMENTOS_POSSIVEIS/PRIORIDADES em
  // scripts/importar_dominio.py — se mudar lá, muda aqui também.
  const FASES = [
    "Não Iniciado", "Parametrização", "Migração de Dados",
    "Testes/Homologação", "Go-live", "Estabilização",
  ];
  const FASE_NAO_APLICAVEL = "Não Aplicável";
  // Escopo do painel: SOMENTE as 3 frentes abaixo (decisão da Ananda em
  // 09/12/2026). Onvio Processos e Kolossus Auditor saíram do painel: as
  // linhas deles podem continuar existindo na planilha, mas são ignoradas
  // na leitura (ver transformRows), então não entram em cards, filtros,
  // gráficos, KPIs, progresso nem no status do cliente (clienteStatus).
  // Para trazer algum de volta, basta incluí-lo nesta lista.
  const DEPARTAMENTOS = [
    "Contabilidade", "Fiscal", "Departamento Pessoal",
  ];
  const PRIORIDADES = ["Alta", "Média", "Baixa"];
  // "Isenta/Imune" adicionada em 13/08/2026 — achada pelo Auditor de
  // divergências (Apps Script) rodado na planilha viva: associações,
  // institutos e igrejas (entidades sem fins lucrativos) já estavam
  // corretamente classificadas assim pela equipe, só que essa opção não
  // existia na lista oficial — o painel não reconhecia o valor.
  const REGIMES = ["Simples Nacional", "Lucro Real", "Lucro Presumido", "Pessoa Física", "Isenta/Imune"];

  // A planilha tem dropdowns pra Fase Atual, Prioridade e Regime
  // Tributário, mas o Google Sheets nem sempre preserva a validação de
  // lista ao importar um .xlsx, e a coluna "Departamento" nunca teve
  // dropdown — se alguém digitar o valor em vez de selecionar da lista
  // (ex.: "Go-Live" com L maiúsculo, "alta" minúsculo, um espaço sobrando,
  // "departamento pessoal" sem maiúsculas), o texto da célula deixa de bater
  // exatamente com a lista canônica que o painel espera. Pra Fase Atual
  // isso é o pior caso: o cálculo de progresso trata como fase
  // desconhecida e conta como 0%, mesmo a pessoa achando que marcou
  // "Go-live" (já causou um bug real de departamento "travado" em 0%). Pra
  // Departamento/Prioridade/Regime o efeito é mais sutil — o valor aparece
  // certo na tela, mas não bate com os filtros/abas (ex.: um cliente com
  // Prioridade "alta" simplesmente não aparece ao filtrar por "Alta").
  //
  // normalizarContraLista() resolve isso pra todos os quatro campos: ignora
  // maiúsculas/minúsculas e espaços nas pontas antes de comparar com a
  // lista conhecida, então "go-live ", "GO-LIVE" ou "Go-Live" caem todos em
  // "Go-live". Se o texto não bater com nada conhecido, mantém como veio —
  // aparece na tela do jeito que foi digitado, mas não entra em cálculos
  // nem em filtros por lista (mesmo comportamento de antes pra esse caso
  // extremo; é um sinal de que a célula precisa de correção manual).
  function normalizarContraLista(bruto, lista, { padrao = null } = {}) {
    const val = String(bruto ?? "").trim();
    if (!val) return padrao;
    const encontrado = lista.find((v) => v.toLowerCase() === val.toLowerCase());
    return encontrado || val;
  }
  const normalizarFase = (bruto) => normalizarContraLista(bruto, [...FASES, FASE_NAO_APLICAVEL], { padrao: FASES[0] });
  const normalizarDepartamento = (bruto) => normalizarContraLista(bruto, DEPARTAMENTOS, { padrao: "" });
  const normalizarPrioridade = (bruto) => normalizarContraLista(bruto, PRIORIDADES, { padrao: "Média" });
  const normalizarRegime = (bruto) => normalizarContraLista(bruto, REGIMES, { padrao: "" });

  const STATUS_LABEL = {
    good: "No prazo",
    good_done: "Concluído",
    warning: "Atenção",
    critical: "Atrasado",
    neutral: "Sem data definida",
    na: "Não aplicável",
  };

  const STATE = {
    clientes: [],       // montado a partir das linhas da planilha
    lastFetch: null,
    filters: {
      dept: "__all__",
      regime: "__all__",
      search: "",
      cidade: "",
      prioridade: "",
      status: "",
    },
    chartView: "resumo", // 'resumo' | 'barras' | 'pizza'
  };

  const $ = (sel, root = document) => root.querySelector(sel);
  const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

  function escapeHtml(str) {
    return String(str ?? "").replace(/[&<>"']/g, (c) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
    }[c]));
  }

  // "Conclusão Prevista" é a ÚNICA data que sobrou na planilha e alimenta
  // TODO o sistema de status de prazo (Atrasado/Atenção/No prazo). O
  // cadastro mestre grava essa data em ISO ("2026-08-20"), mas depois que a
  // coluna passa pela ida-e-volta Planilha Excel → Google Sheets → CSV
  // publicado, o texto que chega pro painel depende de como aquela célula
  // está formatada no Google Sheets — se virou uma data "de verdade" lá
  // (não texto puro), o Sheets pode publicar no formato brasileiro
  // "20/08/2026" em vez de ISO. O parser antigo só entendia ISO — uma
  // célula em formato BR silenciosamente virava "Sem data definida" em vez
  // de calcular o prazo certo, sem erro nenhum aparecer. Esse parser aceita
  // os dois formatos (e cai pro parser nativo do JS como último recurso).
  function parseDataFlexivel(bruto) {
    const val = String(bruto ?? "").trim();
    if (!val) return null;
    let m = val.match(/^(\d{4})-(\d{2})-(\d{2})/); // ISO: 2026-08-20
    if (m) {
      const d = new Date(`${m[1]}-${m[2]}-${m[3]}T00:00:00`);
      return isNaN(d) ? null : d;
    }
    m = val.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/); // BR: 20/08/2026 ou 20/08/26
    if (m) {
      let [, dd, mm, yyyy] = m;
      if (yyyy.length === 2) yyyy = "20" + yyyy;
      const d = new Date(`${yyyy}-${mm.padStart(2, "0")}-${dd.padStart(2, "0")}T00:00:00`);
      return isNaN(d) ? null : d;
    }
    const d = new Date(val); // último recurso: outros formatos que o Sheets possa gerar
    return isNaN(d) ? null : d;
  }

  function fmtDateBR(iso) {
    const d = parseDataFlexivel(iso);
    if (!d) return "—";
    return d.toLocaleDateString("pt-BR");
  }

  function fmtDateTimeBR(d) {
    if (!d) return "—";
    return d.toLocaleString("pt-BR", { dateStyle: "short", timeStyle: "short" });
  }

  // ~27 propriedades rurais importadas da Domínio não trazem cidade/UF
  // preenchidos (só nome + NI). Sem isso, cards e tabela mostravam "/"
  // sozinho pra esses clientes — visualmente quebrado.
  function fmtCidadeUF(cidade, estado) {
    if (!cidade && !estado) return "—";
    if (!cidade) return estado;
    if (!estado) return cidade;
    return `${cidade}/${estado}`;
  }

  function todayStr() {
    return new Date().toISOString().slice(0, 10);
  }

  function depColorVar(dep) {
    if (dep === "Fiscal") return "var(--dep-fiscal)";
    if (dep === "Contabilidade") return "var(--dep-contabilidade)";
    if (dep === "Departamento Pessoal") return "var(--dep-dp)";
    return "var(--text-muted)";
  }

  // Paleta categórica para o gráfico de pizza (fase por posição de cor, não
  // por matiz sequencial): baseada na paleta Okabe-Ito, validada para
  // daltonismo (protanopia/deuteranopia/tritanopia) — diferente da rampa de
  // azul só que reprovava com muitos degraus. Mesmo assim, a fase nunca fica
  // só na cor: toda fatia tem rótulo com texto + contagem na legenda ao lado.
  const FASE_PIE_COLORS = [
    "#9a9a9a", // Não Iniciado
    "#56B4E9", // Parametrização
    "#0072B2", // Migração de Dados
    "#E69F00", // Testes/Homologação
    "#009E73", // Go-live
    "#CC79A7", // Estabilização
  ];
  function faseCorPizza(fase) {
    const i = FASES.indexOf(fase);
    return i >= 0 ? FASE_PIE_COLORS[i % FASE_PIE_COLORS.length] : "#9a9a9a";
  }

  // ------------------------------------------------------------------
  // CSV parsing (RFC4180 simples: aspas, vírgulas e quebras de linha
  // dentro de campo) — sem dependência externa.
  // ------------------------------------------------------------------
  function parseCsv(text) {
    const rows = [];
    let row = [], field = "", inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i], next = text[i + 1];
      if (inQuotes) {
        if (c === '"' && next === '"') { field += '"'; i++; }
        else if (c === '"') { inQuotes = false; }
        else { field += c; }
      } else if (c === '"') {
        inQuotes = true;
      } else if (c === ",") {
        row.push(field); field = "";
      } else if (c === "\n" || c === "\r") {
        if (c === "\r" && next === "\n") i++;
        row.push(field); field = "";
        if (row.length > 1 || row[0] !== "") rows.push(row);
        row = [];
      } else {
        field += c;
      }
    }
    if (field !== "" || row.length) { row.push(field); rows.push(row); }
    if (!rows.length) return [];
    const headers = rows[0].map((h) => h.trim());
    return rows.slice(1)
      .filter((r) => r.some((v) => v !== ""))
      .map((r) => Object.fromEntries(headers.map((h, i) => [h, (r[i] ?? "").trim()])));
  }

  // LGPD (defesa em profundidade): CPF, CAEPF e CEI já deveriam chegar
  // mascarados da planilha, mas se alguma célula vier com o número cheio o
  // painel mascara antes de exibir/exportar. Só um CNPJ VÁLIDO (dígitos
  // verificadores conferidos) é mostrado — e formatado 00.000.000/0000-00.
  // Por que checar o DV: o CAEPF também tem 14 dígitos, então só o tamanho
  // não distingue CAEPF de CNPJ.
  function cnpjValido(d) {
    if (!/^\d{14}$/.test(d) || /^(\d)\1{13}$/.test(d)) return false;
    const calc = (base) => {
      const pesos = base.length === 12 ? [5,4,3,2,9,8,7,6,5,4,3,2] : [6,5,4,3,2,9,8,7,6,5,4,3,2];
      const soma = base.split("").reduce((s, n, i) => s + Number(n) * pesos[i], 0);
      const r = soma % 11;
      return r < 2 ? 0 : 11 - r;
    };
    const d1 = calc(d.slice(0, 12));
    const d2 = calc(d.slice(0, 12) + d1);
    return d.endsWith(`${d1}${d2}`);
  }

  function exibirNI(bruto) {
    const val = String(bruto ?? "").trim();
    if (!val || val.includes("*")) return val; // vazio ou já mascarado na origem
    const d = val.replace(/\D/g, "");
    if (cnpjValido(d)) return d.replace(/^(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})$/, "$1.$2.$3/$4-$5");
    if (!d) return val; // texto sem número (ex.: "—")
    return "***.***.***-**"; // CPF / CAEPF / CEI: nunca exibir
  }

  function inferTipoNI(ni) {
    const digits = (ni || "").replace(/[^0-9]/g, "");
    if (ni.includes("*")) return "cpf"; // mascarado (ver gerar_dados.py)
    return digits.length === 14 ? "cnpj" : "cpf";
  }

  // Agrupa as linhas achatadas (cliente x departamento) da planilha na
  // mesma estrutura {clientes:[{..., departamentos:{dep: track}}]} que o
  // resto do painel já sabe renderizar.
  function transformRows(rows) {
    const porCliente = new Map();
    for (const r of rows) {
      const nome = r["Cliente"];
      if (!nome) continue;
      if (!porCliente.has(nome)) {
        porCliente.set(nome, {
          id: nome,
          nome,
          ni: exibirNI(r["CPF/CNPJ/CAEPF"]),
          tipoNI: inferTipoNI(r["CPF/CNPJ/CAEPF"] || ""),
          cidade: r["Cidade"] || "",
          estado: r["UF"] || "",
          regimeTributario: normalizarRegime(r["Regime Tributário"]),
          departamentos: {},
        });
      }
      const cliente = porCliente.get(nome);
      // Regime Tributário é campo por CLIENTE, repetido em toda linha de
      // departamento dele na planilha — se uma linha divergir das outras
      // (célula editada em só uma delas por engano), avisa no console em
      // vez de mascarar o problema silenciosamente.
      const regimeLinha = normalizarRegime(r["Regime Tributário"]);
      if (regimeLinha && cliente.regimeTributario && regimeLinha !== cliente.regimeTributario) {
        console.warn(`Planilha: "${nome}" tem Regime Tributário divergente entre linhas ("${cliente.regimeTributario}" vs "${regimeLinha}") — confira na planilha.`);
      }
      const dep = normalizarDepartamento(r["Departamento"]);
      // Só entram as frentes do escopo (DEPARTAMENTOS). Linhas de outros
      // departamentos (Onvio, Kolossus) ou com nome não reconhecido são
      // descartadas aqui, antes de qualquer cálculo.
      if (!dep || !DEPARTAMENTOS.includes(dep)) continue;
      cliente.departamentos[dep] = {
        faseAtual: normalizarFase(r["Fase Atual"]),
        responsavel: r["Responsável"] || "",
        prioridade: normalizarPrioridade(r["Prioridade"]),
        dataConclusaoPrevista: r["Conclusão Prevista"] || null,
        observacoes: r["Observações"] || "",
      };
    }
    // Cliente que só tinha linhas fora do escopo fica sem departamento:
    // não aparece no painel nem distorce os totais.
    return Array.from(porCliente.values())
      .filter((c) => Object.keys(c.departamentos).length > 0);
  }

  // Mantém só os departamentos do escopo (usado nos dados embutidos).
  function somenteEscopo(deps) {
    const out = {};
    for (const [dep, track] of Object.entries(deps || {})) {
      const d = normalizarDepartamento(dep);
      if (DEPARTAMENTOS.includes(d)) out[d] = track;
    }
    return out;
  }

  // ------------------------------------------------------------------
  // Carregamento
  // ------------------------------------------------------------------
  async function loadData() {
    // Uma versão "instantânea" do painel (ex.: pré-visualização) pode embutir
    // os dados direto na página via window.__EMBEDDED_DATA__, dispensando
    // fetch — usado pelo build de snapshot standalone (ver scripts/).
    if (window.__EMBEDDED_DATA__) {
      // O build_snapshot.py embute o data/clientes.json inteiro
      // ({versaoSchema, ..., clientes:[...]}); aceita também só a lista.
      const emb = window.__EMBEDDED_DATA__;
      STATE.clientes = (Array.isArray(emb) ? emb : emb.clientes || [])
        .map((c) => ({ ...c, ni: exibirNI(c.ni), departamentos: somenteEscopo(c.departamentos) }))
        .filter((c) => Object.keys(c.departamentos).length > 0);
      STATE.lastFetch = new Date();
      return;
    }
    const url = window.APP_CONFIG && window.APP_CONFIG.sheetCsvUrl;
    if (!url) {
      throw new Error(
        "js/config.js ainda não tem sheetCsvUrl preenchido. Publique a planilha na web " +
        "(Arquivo > Compartilhar > Publicar na web) e cole o link CSV em config.js."
      );
    }
    const res = await fetch(url + (url.includes("?") ? "&" : "?") + "_=" + Date.now(), { cache: "no-store" });
    if (!res.ok) throw new Error(`Não foi possível carregar a planilha publicada (HTTP ${res.status}).`);
    const text = await res.text();
    STATE.clientes = transformRows(parseCsv(text));
    STATE.lastFetch = new Date();
  }

  // ------------------------------------------------------------------
  // Status de prazo de uma trilha (cliente + departamento)
  // ------------------------------------------------------------------
  function trackStatus(track) {
    if (track.faseAtual === FASE_NAO_APLICAVEL) {
      return { key: "na", label: STATUS_LABEL.na };
    }
    if (track.faseAtual === "Estabilização" || track.faseAtual === "Go-live") {
      return { key: "good", cls: "good", label: STATUS_LABEL.good_done };
    }
    if (track.dataConclusaoPrevista) {
      const hoje = new Date(todayStr() + "T00:00:00");
      const prevista = parseDataFlexivel(track.dataConclusaoPrevista);
      if (prevista) {
        const diffDias = Math.round((prevista - hoje) / 86400000);
        if (diffDias < 0) return { key: "critical", cls: "critical", label: STATUS_LABEL.critical };
        if (diffDias <= 7) return { key: "warning", cls: "warning", label: STATUS_LABEL.warning };
        return { key: "good", cls: "good", label: STATUS_LABEL.good };
      }
    }
    return { key: "neutral", cls: "neutral", label: STATUS_LABEL.neutral };
  }

  function trackProgress01(track) {
    if (track.faseAtual === FASE_NAO_APLICAVEL) return null;
    // Go-live e Estabilização contam como 100% — trackStatus() já trata as
    // duas como "Concluído" (rótulo good_done); manter os dois em 100% aqui
    // evita a inconsistência de um cliente "Concluído" no crachá de status
    // mas preso em 80% na barra de progresso.
    if (track.faseAtual === "Go-live" || track.faseAtual === "Estabilização") return 1;
    const idx = FASES.indexOf(track.faseAtual);
    return idx < 0 ? 0 : idx / (FASES.length - 1);
  }

  // ------------------------------------------------------------------
  // Enumeração filtrada de trilhas (cliente + departamento)
  // ------------------------------------------------------------------
  function normalize(s) {
    return String(s ?? "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
  }

  function allTracks({ ignoreDeptTab = false } = {}) {
    const f = STATE.filters;
    const out = [];
    for (const cliente of STATE.clientes) {
      if (f.search) {
        const hay = normalize(cliente.nome + " " + cliente.ni + " " + cliente.cidade);
        if (!hay.includes(normalize(f.search))) continue;
      }
      if (f.cidade && cliente.cidade !== f.cidade) continue;
      if (f.regime !== "__all__" && (cliente.regimeTributario || "") !== f.regime) continue;

      for (const dep of Object.keys(cliente.departamentos || {})) {
        if (!ignoreDeptTab && f.dept !== "__all__" && dep !== f.dept) continue;
        const track = cliente.departamentos[dep];
        if (f.prioridade && track.prioridade !== f.prioridade) continue;
        if (f.status) {
          const st = trackStatus(track);
          if (st.key !== f.status) continue;
        }
        out.push({ cliente, dep, track });
      }
    }
    return out;
  }

  // ------------------------------------------------------------------
  // Status agregado do CLIENTE ("Cliente no prazo?")
  //
  // Regra (definida com a Ananda):
  //  - considera TODOS os departamentos do cliente, não só o filtro atual;
  //  - se todos os departamentos aplicáveis estão em Go-live/Estabilização
  //    → "Concluído";
  //  - senão, vale o PIOR status entre os departamentos em andamento
  //    (Atrasado > Atenção > Sem data definida > No prazo): um único
  //    departamento atrasado deixa o cliente inteiro "Atrasado";
  //  - "Sem data definida" NÃO conta como no prazo (sem data não há como
  //    afirmar que está em dia);
  //  - cliente 100% "Não aplicável" fica neutro.
  // ------------------------------------------------------------------
  const CLIENTE_STATUS = {
    done:     { key: "done",     label: "Concluído",          icon: "✓", noPrazo: true },
    good:     { key: "good",     label: "No prazo",           icon: "✓", noPrazo: true },
    warning:  { key: "warning",  label: "Atenção (≤ 7 dias)", icon: "!", noPrazo: false },
    critical: { key: "critical", label: "Atrasado",           icon: "✗", noPrazo: false },
    neutral:  { key: "neutral",  label: "Sem data definida",  icon: "•", noPrazo: false },
    na:       { key: "na",       label: "Não aplicável",      icon: "–", noPrazo: false },
  };
  const PIOR_PRIMEIRO = ["critical", "warning", "neutral", "good"];

  function clienteStatus(cliente) {
    const tracks = Object.values(cliente.departamentos || {})
      .filter((t) => t.faseAtual !== FASE_NAO_APLICAVEL);
    if (!tracks.length) return CLIENTE_STATUS.na;
    const emAndamento = tracks.filter((t) => t.faseAtual !== "Go-live" && t.faseAtual !== "Estabilização");
    if (!emAndamento.length) return CLIENTE_STATUS.done;
    const chaves = new Set(emAndamento.map((t) => trackStatus(t).key));
    const pior = PIOR_PRIMEIRO.find((k) => chaves.has(k)) || "neutral";
    return CLIENTE_STATUS[pior];
  }

  function diasAtraso(track) {
    const prevista = parseDataFlexivel(track.dataConclusaoPrevista);
    if (!prevista) return null;
    const hoje = new Date(todayStr() + "T00:00:00");
    return Math.round((hoje - prevista) / 86400000);
  }

  function isConcluida(track) {
    return track.faseAtual === "Go-live" || track.faseAtual === "Estabilização";
  }

  function pctMedio(tracks) {
    const aplic = tracks.filter((t) => t.track.faseAtual !== FASE_NAO_APLICAVEL);
    if (!aplic.length) return null;
    return Math.round(100 * aplic.reduce((s, t) => s + trackProgress01(t.track), 0) / aplic.length);
  }

  // ------------------------------------------------------------------
  // Resumo executivo (frase-síntese + semáforo geral)
  // ------------------------------------------------------------------
  function renderExecSummary() {
    const tracks = allTracks();
    const clientes = uniqueClientes(tracks);
    const aplicaveis = clientes.filter((c) => clienteStatus(c).key !== "na");
    const st = aplicaveis.map(clienteStatus);
    const nAtrasados = st.filter((s) => s.key === "critical").length;
    const nAtencao = st.filter((s) => s.key === "warning").length;
    const nNoPrazo = st.filter((s) => s.noPrazo).length;
    const nSemData = st.filter((s) => s.key === "neutral").length;
    const pct = pctMedio(tracks);

    // Semáforo geral: vermelho se ≥ 15% dos clientes estão atrasados;
    // âmbar se há qualquer atraso/atenção; verde se todos no prazo ou
    // concluídos; cinza se não há prazo suficiente para avaliar.
    let rag = "neutral", ragLabel = "Sem base de prazo";
    if (aplicaveis.length) {
      if (nAtrasados / aplicaveis.length >= 0.15) { rag = "critical"; ragLabel = "Crítico"; }
      else if (nAtrasados || nAtencao) { rag = "warning"; ragLabel = "Atenção"; }
      else if (nNoPrazo === aplicaveis.length) { rag = "good"; ragLabel = "Em dia"; }
    }

    const porDep = DEPARTAMENTOS
      .map((dep) => ({ dep, pct: pctMedio(allTracks({ ignoreDeptTab: true }).filter((t) => t.dep === dep)) }))
      .filter((d) => d.pct !== null)
      .sort((a, b) => b.pct - a.pct);
    const lider = porDep[0], ultimo = porDep[porDep.length - 1];

    const partes = [];
    partes.push(`A migração está com <strong>${pct ?? 0}% de conclusão média</strong> em ${aplicaveis.length} cliente(s) na visão atual.`);
    if (aplicaveis.length) {
      partes.push(`<strong>${nNoPrazo}</strong> estão no prazo ou concluídos` +
        (nAtrasados ? `, <strong>${nAtrasados}</strong> têm ao menos um departamento atrasado` : "") +
        (nAtencao ? `, <strong>${nAtencao}</strong> vencem em até 7 dias` : "") +
        (nSemData ? ` e <strong>${nSemData}</strong> ainda não têm data prevista` : "") + ".");
    }
    if (lider && ultimo && lider.dep !== ultimo.dep) {
      partes.push(`Mais avançado: <strong>${escapeHtml(lider.dep)}</strong> (${lider.pct}%). Mais atrasado: <strong>${escapeHtml(ultimo.dep)}</strong> (${ultimo.pct}%).`);
    }

    const el = $("#execSummary");
    el.dataset.rag = rag;
    el.innerHTML = `
      <div class="rag">
        <span class="rag-label">Situação geral</span>
        <span class="rag-pill ${rag}"><span class="led"></span>${ragLabel}</span>
      </div>
      <p class="exec-text">${partes.join(" ")}</p>
    `;
  }

  function uniqueClientes(tracks) {
    const m = new Map();
    for (const t of tracks) m.set(t.cliente.id, t.cliente);
    return Array.from(m.values());
  }

  // ------------------------------------------------------------------
  // KPIs
  // ------------------------------------------------------------------
  function renderKpis() {
    const tracks = allTracks();
    const clientes = uniqueClientes(tracks);
    const aplicaveis = tracks.filter((t) => t.track.faseAtual !== FASE_NAO_APLICAVEL);
    // Go-live e Estabilização são cards separados por pedido da Ananda,
    // mesmo os dois contando como 100% na barra de progresso.
    const concluidosGoLive = aplicaveis.filter((t) => t.track.faseAtual === "Go-live").length;
    const concluidosEstabilizacao = aplicaveis.filter((t) => t.track.faseAtual === "Estabilização").length;
    const naoIniciados = aplicaveis.filter((t) => t.track.faseAtual === "Não Iniciado").length;
    const pctGeral = pctMedio(tracks) ?? 0;
    const pctDe = (n) => aplicaveis.length ? Math.round(100 * n / aplicaveis.length) : 0;

    // "Clientes no prazo" usa o status agregado do cliente (clienteStatus)
    const cliAplic = clientes.filter((c) => clienteStatus(c).key !== "na");
    const stCli = cliAplic.map(clienteStatus);
    const noPrazo = stCli.filter((s) => s.noPrazo).length;
    const algumAtrasado = stCli.some((s) => s.key === "critical");
    const clsNoPrazo = !cliAplic.length ? "" : noPrazo === cliAplic.length ? "good" : algumAtrasado ? "critical" : "warning";

    // Contagens de TRILHAS (cliente × departamento), não percentuais —
    // o rodapé "de X trilhas (Y%)" evita a confusão "100 trilhas = 100%".
    const tiles = [
      { label: "Clientes na visão", value: clientes.length, sub: `${aplicaveis.length} trilha(s) aplicável(is)`, cls: "accent" },
      { label: "% concluído (médio)", value: pctGeral + "%", sub: "média pela fase de cada trilha", bar: pctGeral, cls: "accent" },
      { label: "Clientes no prazo", value: `${noPrazo}<small> / ${cliAplic.length}</small>`, sub: "todos os departamentos em dia ou concluídos", cls: clsNoPrazo },
      { label: "Concluídas · Go-live", value: concluidosGoLive, sub: `de ${aplicaveis.length} trilhas (${pctDe(concluidosGoLive)}%)`, cls: concluidosGoLive ? "good" : "" },
      { label: "Concluídas · Estabilização", value: concluidosEstabilizacao, sub: `de ${aplicaveis.length} trilhas (${pctDe(concluidosEstabilizacao)}%) — etapa final`, cls: concluidosEstabilizacao ? "good" : "" },
      { label: "Não iniciadas", value: naoIniciados, sub: `de ${aplicaveis.length} trilhas (${pctDe(naoIniciados)}%)`, cls: "" },
    ];

    $("#kpiRow").innerHTML = tiles.map((t) => `
      <div class="kpi-tile ${t.cls || ""}">
        <div class="label">${escapeHtml(t.label)}</div>
        <div class="value">${t.value}</div>
        ${t.bar !== undefined ? `<div class="mini-track"><div class="mini-fill" style="width:${t.bar}%"></div></div>` : ""}
        <div class="sub">${escapeHtml(t.sub)}</div>
      </div>
    `).join("");
  }

  // ------------------------------------------------------------------
  // Progresso por departamento (meters) + Riscos
  // ------------------------------------------------------------------
  // As 3 frentes: um card por departamento com anel de % concluído,
  // números-chave e uma faixa fina com a distribuição por fase.
  // Sempre calculado sobre TODAS as frentes (ignora a aba selecionada),
  // para comparar lado a lado; a frente selecionada fica destacada.
  function renderFrentes() {
    const base = allTracks({ ignoreDeptTab: true });
    const sel = STATE.filters.dept;
    $("#frentes").innerHTML = DEPARTAMENTOS.map((dep) => {
      const tracks = base.filter((t) => t.dep === dep && t.track.faseAtual !== FASE_NAO_APLICAVEL);
      const pct = pctMedio(tracks) ?? 0;
      const st = (k) => tracks.filter((t) => !isConcluida(t.track) && trackStatus(t.track).key === k).length;
      const done = tracks.filter((t) => isConcluida(t.track)).length;
      const atras = st("critical"), vence = st("warning"), semData = st("neutral");
      const naoIni = tracks.filter((t) => t.track.faseAtual === "Não Iniciado").length;
      const saude = !tracks.length ? ["neutral", "Sem trilhas"]
        : atras ? ["critical", `${atras} atrasada(s)`]
        : vence ? ["warning", `${vence} vence(m) em 7 dias`]
        : done === tracks.length ? ["good", "Concluída"]
        : semData ? ["neutral", `${semData} sem data`] : ["good", "No prazo"];
      const counts = countsPorFase(tracks);
      const faixa = tracks.length ? FASES.map((fase, i) => counts[i]
        ? `<span style="flex:${counts[i]}; background:${faseCorPizza(fase)}" title="${escapeHtml(`${fase}: ${counts[i]}`)}"></span>` : "").join("") : "";
      const color = depColorVar(dep);
      const ativo = sel === dep ? "true" : sel === "__all__" ? "" : "false";
      return `
        <button class="frente" data-dep="${escapeHtml(dep)}" data-active="${ativo}" style="--dep-cor:${color}"
                title="Clique para ver só ${escapeHtml(dep)} (clique de novo para voltar à visão geral)">
          <div class="frente-head">
            <span class="frente-nome">${escapeHtml(dep)}</span>
            <span class="rag-pill ${saude[0]}"><span class="led"></span>${escapeHtml(saude[1])}</span>
          </div>
          <div class="frente-body">
            <div class="ring" style="--pct:${pct}" role="img" aria-label="${escapeHtml(dep)}: ${pct}% concluído">
              <div class="ring-in"><strong>${pct}%</strong><span>concluído</span></div>
            </div>
            <dl class="frente-stats">
              <div><dt>Concluídas</dt><dd>${done}<small> / ${tracks.length}</small></dd></div>
              <div class="${atras ? "is-critical" : ""}"><dt>Atrasadas</dt><dd>${atras}</dd></div>
              <div class="${vence ? "is-warning" : ""}"><dt>Vencem ≤ 7 dias</dt><dd>${vence}</dd></div>
              <div><dt>Não iniciadas</dt><dd>${naoIni}</dd></div>
            </dl>
          </div>
          <div class="frente-faixa" aria-hidden="true">${faixa}</div>
        </button>`;
    }).join("");
    $$("#frentes .frente").forEach((b) => b.addEventListener("click", () => {
      STATE.filters.dept = STATE.filters.dept === b.dataset.dep ? "__all__" : b.dataset.dep;
      renderAll();
    }));
  }

  function renderRisks() {
    const tracks = allTracks().filter((t) => t.track.faseAtual !== FASE_NAO_APLICAVEL);
    const abertas = tracks.filter((t) => !isConcluida(t.track));
    const atrasadas = abertas
      .filter((t) => trackStatus(t.track).key === "critical")
      .map((t) => ({ ...t, dias: diasAtraso(t.track) }))
      .sort((a, b) => b.dias - a.dias);
    const vencendo = abertas.filter((t) => trackStatus(t.track).key === "warning");
    const semData = abertas.filter((t) => trackStatus(t.track).key === "neutral");
    const semResp = abertas.filter((t) => !t.track.responsavel);
    const altaParada = abertas.filter((t) => t.track.prioridade === "Alta" && t.track.faseAtual === "Não Iniciado");

    const top = (arr, fmt) => arr.slice(0, 3).map(fmt).join("; ") + (arr.length > 3 ? `; +${arr.length - 3}` : "");
    const nomeDep = (t) => `<b>${escapeHtml(t.cliente.nome)}</b> (${escapeHtml(t.dep)})`;

    const items = [
      { n: atrasadas.length, cls: "critical", title: "Trilhas atrasadas",
        desc: atrasadas.length ? top(atrasadas, (t) => `${nomeDep(t)} ${t.dias}d`) : "Nenhuma trilha com prazo vencido.",
        action: { status: "critical" } },
      { n: vencendo.length, cls: "warning", title: "Vencem em até 7 dias",
        desc: vencendo.length ? top(vencendo, nomeDep) : "Nada vencendo nesta semana.",
        action: { status: "warning" } },
      { n: altaParada.length, cls: altaParada.length ? "warning" : "good", title: "Prioridade alta ainda não iniciada",
        desc: altaParada.length ? top(altaParada, nomeDep) : "Todas as trilhas de prioridade alta já começaram.",
        action: { prioridade: "Alta" } },
      { n: semData.length, cls: "neutral", title: "Sem data de conclusão prevista",
        desc: "Sem data não é possível medir prazo. Preencher na planilha.",
        action: { status: "neutral" } },
      { n: semResp.length, cls: "neutral", title: "Sem responsável definido",
        desc: "Trilhas em aberto sem dono. Definir responsável na planilha.", action: null },
    ];

    $("#riskList").innerHTML = items.map((it, i) => {
      const tag = it.action && it.n ? "button" : "div";
      return `
        <${tag} class="risk-item ${it.n ? it.cls : "good"}" ${tag === "button" ? `data-risk="${i}"` : ""}>
          <div class="risk-count">${it.n}</div>
          <div><div class="risk-title">${escapeHtml(it.title)}</div><div class="risk-desc">${it.desc}</div></div>
          ${tag === "button" ? `<span class="risk-go">Ver →</span>` : "<span></span>"}
        </${tag}>`;
    }).join("");

    $$("#riskList [data-risk]").forEach((b) => b.addEventListener("click", () => {
      const a = items[+b.dataset.risk].action;
      if (a.status !== undefined) STATE.filters.status = a.status;
      if (a.prioridade !== undefined) STATE.filters.prioridade = a.prioridade;
      renderAll();
      $("#execSummary").scrollIntoView({ behavior: "smooth", block: "start" });
    }));
  }

  // ------------------------------------------------------------------
  // Gráficos de fase por departamento: Resumo (barra 100% empilhada),
  // Barras (um card por departamento) e Pizza (rosca)
  // ------------------------------------------------------------------
  // Texto legível sobre cada cor de fase (contraste AA)
  const FASE_TEXT_COLORS = ["#111", "#111", "#fff", "#111", "#fff", "#111"];

  function countsPorFase(tracks) {
    return FASES.map((fase) => tracks.filter((t) => t.track.faseAtual === fase).length);
  }

  function renderChartResumo(base) {
    return DEPARTAMENTOS.map((dep) => {
      const tracks = base.filter((t) => t.dep === dep);
      const counts = countsPorFase(tracks);
      const total = counts.reduce((s, c) => s + c, 0);
      const segs = total ? FASES.map((fase, i) => {
        if (!counts[i]) return "";
        const w = (counts[i] / total) * 100;
        const tip = `${dep} · ${fase}: ${counts[i]} (${Math.round(w)}%)`;
        return `<div class="stack-seg" style="width:${w}%; background:${faseCorPizza(fase)}; color:${FASE_TEXT_COLORS[i]}" title="${escapeHtml(tip)}">${w >= 6 ? counts[i] : ""}</div>`;
      }).join("") : `<span class="stack-empty">Nenhuma trilha aplicável</span>`;
      return `
        <div class="stack-row">
          <div class="lbl"><span class="dot" style="background:${depColorVar(dep)}"></span>${escapeHtml(dep)}</div>
          <div class="stack-bar" role="img" aria-label="${escapeHtml(dep)}: ${FASES.map((f, i) => `${f} ${counts[i]}`).join(", ")}">${segs}</div>
          <div class="tot">${total} trilha(s)</div>
        </div>`;
    }).join("");
  }

  function renderChartCardBars(dep, tracks, counts) {
    const max = Math.max(1, ...counts);
    const color = depColorVar(dep);
    return FASES.map((fase, i) => `
      <div class="hbar-row">
        <div class="lbl">${escapeHtml(fase)}</div>
        <div class="hbar-track"><div class="hbar-fill" style="width:${(counts[i] / max) * 100}%; background:${color};"></div></div>
        <div class="count">${counts[i]}</div>
      </div>
    `).join("");
  }

  function renderChartCardPie(dep, tracks, counts) {
    const total = counts.reduce((s, c) => s + c, 0);
    if (!total) return `<div class="kcol-empty">Nenhuma trilha aplicável neste departamento</div>`;
    let acc = 0;
    const stops = FASES.map((fase, i) => {
      const from = (acc / total) * 100;
      acc += counts[i];
      const to = (acc / total) * 100;
      return `${faseCorPizza(fase)} ${from}% ${to}%`;
    }).join(", ");
    const legend = FASES.map((fase, i) => {
      if (!counts[i]) return "";
      const pct = Math.round((counts[i] / total) * 100);
      return `
        <div class="pie-legend-row">
          <span class="sw" style="background:${faseCorPizza(fase)}"></span>
          <span class="pie-legend-lbl">${escapeHtml(fase)}</span>
          <span class="pie-legend-val">${counts[i]} (${pct}%)</span>
        </div>`;
    }).join("");
    return `
      <div class="pie-row">
        <div class="pie-visual" data-total="${total}" style="background: conic-gradient(${stops});" role="img"
             aria-label="Distribuição de ${escapeHtml(dep)} por fase: ${FASES.map((f, i) => `${f} ${counts[i]}`).join(", ")}"></div>
        <div class="pie-legend">${legend}</div>
      </div>`;
  }

  function renderCharts() {
    const base = allTracks({ ignoreDeptTab: true });
    const grid = $("#chartGrid");
    if (STATE.chartView === "resumo") {
      grid.className = "";
      grid.innerHTML = renderChartResumo(base);
    } else {
      grid.className = "chart-grid";
      grid.innerHTML = DEPARTAMENTOS.map((dep) => {
        const tracks = base.filter((t) => t.dep === dep);
        const counts = countsPorFase(tracks);
        const body = STATE.chartView === "pizza"
          ? renderChartCardPie(dep, tracks, counts)
          : renderChartCardBars(dep, tracks, counts);
        return `
          <div class="chart-card">
            <div class="chart-head">
              <strong style="color:${depColorVar(dep)}">${escapeHtml(dep)}</strong>
              <span style="color:var(--text-muted); font-size:11px;">${tracks.length} trilha(s)</span>
            </div>
            ${body}
          </div>`;
      }).join("");
    }
    // Legenda das fases (só onde a cor representa fase)
    $("#chartLegend").innerHTML = STATE.chartView === "barras" ? "" :
      FASES.map((f) => `<span><span class="sw" style="background:${faseCorPizza(f)}"></span>${escapeHtml(f)}</span>`).join("");
  }

  // ------------------------------------------------------------------
  // Filtros: opções dos selects, abas de departamento e chips ativos
  // ------------------------------------------------------------------
  const STATUS_OPCOES = [
    ["good", "No prazo / Concluído"], ["warning", "Atenção (≤ 7 dias)"], ["critical", "Atrasado"],
    ["neutral", "Sem data definida"], ["na", "Não aplicável"],
  ];

  function fillSelect(sel, placeholder, opcoes, valorAtual) {
    sel.innerHTML = `<option value="">${escapeHtml(placeholder)}</option>` +
      opcoes.map(([v, l]) => `<option value="${escapeHtml(v)}">${escapeHtml(l)}</option>`).join("");
    // Reaplica a seleção: antes, recriar as opções a cada filtro fazia o
    // select voltar visualmente para "Todas…" com o filtro ainda ativo.
    sel.value = valorAtual || "";
  }

  function populateFilterOptions() {
    const f = STATE.filters;
    // .filter(Boolean) exclui cidade em branco (~27 propriedades rurais sem endereço)
    const cidades = [...new Set(STATE.clientes.map((c) => c.cidade).filter(Boolean))].sort();
    fillSelect($("#fCidade"), "Todas as cidades", cidades.map((c) => [c, c]), f.cidade);
    fillSelect($("#fPrioridade"), "Todas as prioridades", PRIORIDADES.map((p) => [p, p]), f.prioridade);
    fillSelect($("#fStatus"), "Todos os status", STATUS_OPCOES, f.status);
    fillSelect($("#fRegime"), "Todos os regimes", REGIMES.map((r) => [r, r]), f.regime === "__all__" ? "" : f.regime);

    $("#depTabs").innerHTML = ["__all__", ...DEPARTAMENTOS].map((d) => `
      <button data-dep="${escapeHtml(d)}" data-active="${f.dept === d}" role="tab" aria-selected="${f.dept === d}">
        ${d === "__all__" ? "Visão geral" : `<span class="dot" style="background:${depColorVar(d)}"></span>${escapeHtml(d)}`}
      </button>
    `).join("");
    $$("#depTabs button").forEach((b) => b.addEventListener("click", () => {
      STATE.filters.dept = b.dataset.dep;
      renderAll();
    }));
  }

  function renderActiveChips() {
    const f = STATE.filters;
    const chips = [];
    if (f.dept !== "__all__") chips.push(["dept", `Departamento: ${f.dept}`]);
    if (f.regime !== "__all__") chips.push(["regime", `Regime: ${f.regime}`]);
    if (f.search) chips.push(["search", `Busca: "${f.search}"`]);
    if (f.cidade) chips.push(["cidade", `Cidade: ${f.cidade}`]);
    if (f.prioridade) chips.push(["prioridade", `Prioridade: ${f.prioridade}`]);
    if (f.status) chips.push(["status", `Status: ${(STATUS_OPCOES.find(([v]) => v === f.status) || [, f.status])[1]}`]);

    $("#activeChips").innerHTML = chips.map(([k, l]) =>
      `<span class="chip">${escapeHtml(l)}<button data-chip="${k}" aria-label="Remover filtro ${escapeHtml(l)}">✕</button></span>`).join("");
    $("#btnClear").classList.toggle("hidden", !chips.length);
    $$("#activeChips [data-chip]").forEach((b) => b.addEventListener("click", () => limparFiltro(b.dataset.chip)));
  }

  function limparFiltro(k) {
    const padrao = { dept: "__all__", regime: "__all__", search: "", cidade: "", prioridade: "", status: "" };
    if (k) STATE.filters[k] = padrao[k];
    else Object.assign(STATE.filters, padrao);
    if (!k || k === "search") $("#search").value = "";
    renderAll();
  }

  // ------------------------------------------------------------------
  // Exportar cópia local (backup / análise offline)
  // ------------------------------------------------------------------
  function exportJson() {
    const blob = new Blob([JSON.stringify(STATE.clientes, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "clientes_snapshot.json";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  // ------------------------------------------------------------------
  // UI utilitária
  // ------------------------------------------------------------------
  function showToast(msg) {
    const t = $("#toast");
    t.textContent = msg;
    t.classList.add("show");
    clearTimeout(showToast._h);
    showToast._h = setTimeout(() => t.classList.remove("show"), 3200);
  }

  function renderAll() {
    populateFilterOptions();
    renderActiveChips();
    renderExecSummary();
    renderKpis();
    renderFrentes();
    renderRisks();
    renderCharts();
    setChartViewButtons();
    const atualizado = STATE.lastFetch ? fmtDateTimeBR(STATE.lastFetch) : "—";
    $("#headerMeta").textContent = `Fonte: Google Sheets · atualizado em ${atualizado} · ${STATE.clientes.length} clientes`;
  }

  async function refresh({ silent = false } = {}) {
    try {
      await loadData();
      renderAll();
      if (!silent) showToast("Dados atualizados da planilha.");
    } catch (e) {
      showToast("Erro ao atualizar: " + e.message);
    }
  }

  function wireStaticControls() {
    let debounce;
    $("#search").addEventListener("input", (e) => {
      clearTimeout(debounce);
      debounce = setTimeout(() => { STATE.filters.search = e.target.value; renderAll(); }, 150);
    });
    $("#fCidade").addEventListener("change", (e) => { STATE.filters.cidade = e.target.value; renderAll(); });
    $("#fPrioridade").addEventListener("change", (e) => { STATE.filters.prioridade = e.target.value; renderAll(); });
    $("#fStatus").addEventListener("change", (e) => { STATE.filters.status = e.target.value; renderAll(); });
    $("#fRegime").addEventListener("change", (e) => { STATE.filters.regime = e.target.value || "__all__"; renderAll(); });
    $("#btnClear").addEventListener("click", () => limparFiltro());

    ["Resumo", "Barras", "Pizza"].forEach((v) => {
      $("#viewChart" + v).addEventListener("click", () => {
        STATE.chartView = v.toLowerCase();
        try { localStorage.setItem("painelChartView", STATE.chartView); } catch (e) {}
        setChartViewButtons();
        renderCharts();
      });
    });

    $("#btnExport").addEventListener("click", exportJson);
    $("#btnPrint").addEventListener("click", () => window.print());
    $("#btnRefresh").addEventListener("click", () => refresh());

    $("#themeToggle").addEventListener("click", () => {
      const html = document.documentElement;
      const current = html.dataset.theme === "dark" ? "dark" :
        (html.dataset.theme === "light" ? "light" : (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"));
      html.dataset.theme = current === "dark" ? "light" : "dark";
      $("#themeToggle").textContent = html.dataset.theme === "dark" ? "☀️" : "🌙";
    });
  }

  function setChartViewButtons() {
    ["resumo", "barras", "pizza"].forEach((v) => {
      $("#viewChart" + v[0].toUpperCase() + v.slice(1)).setAttribute("aria-pressed", STATE.chartView === v);
    });
  }

  async function init() {
    try {
      const cv = localStorage.getItem("painelChartView");
      if (["resumo", "barras", "pizza"].includes(cv)) STATE.chartView = cv;
    } catch (e) { /* localStorage indisponível — usa os padrões */ }
    try {
      await loadData();
    } catch (e) {
      $("#app").innerHTML = `<div class="load-error"><strong>Erro ao carregar dados.</strong><br>${escapeHtml(e.message)}</div>`;
      return;
    }
    const cfg = window.APP_CONFIG || {};
    const linkPlanilha = cfg.sheetEditUrl || cfg.sheetCsvUrl;
    if (linkPlanilha) $("#btnSheet").href = linkPlanilha;
    else $("#btnSheet").classList.add("hidden");
    wireStaticControls();
    renderAll();
  }

  document.addEventListener("DOMContentLoaded", init);
})();
