/* ============================================================
   store.js — modelo de dados, cálculo de saldos e persistência
   Sem dependências de DOM. Testável em Node (ver tests/).
   ============================================================ */
(function (global) {
  'use strict';

  const STORE_KEY = 'estoque-prox.v1';
  const SCHEMA_VERSION = 4;
  const MOV = { ENTRADA: 'entrada', SAIDA: 'saida', AJUSTE: 'ajuste' };
  const MOV_LABEL = { entrada: 'Entrada', saida: 'Saída', ajuste: 'Ajuste' };
  const LIMITES = { sku: 40, nome: 120, categoria: 40, unidade: 6, fornecedor: 60, local: 40, obs: 500, motivo: 120, doc: 40, img: 400000, leadTime: 365, seguranca: 999999 };
  const RE_IMG = /^data:image\/(?:png|jpe?g|webp);base64,[A-Za-z0-9+/=]+$/i;

  /* ---------- utilidades ---------- */
  const pad = (n) => String(n).padStart(2, '0');
  const uid = (prefixo) => (prefixo ? prefixo + '-' : '') + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  const clamp = (v, max) => String(v == null ? '' : v).slice(0, max);

  /** Aceita apenas data URL raster (PNG/JPG/WebP) dentro do limite de armazenamento. */
  function imagemValida(v) {
    const s = String(v == null ? '' : v);
    if (!s || s.length > LIMITES.img || !RE_IMG.test(s)) return '';
    return s;
  }

  function today(d) {
    const t = d || new Date();
    return `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}`;
  }
  function nowStamp(d) {
    const t = d || new Date();
    return `${today(t)} ${pad(t.getHours())}:${pad(t.getMinutes())}:${pad(t.getSeconds())}`;
  }
  function fileStamp(d) {
    const t = d || new Date();
    return `${t.getFullYear()}${pad(t.getMonth() + 1)}${pad(t.getDate())}_${pad(t.getHours())}${pad(t.getMinutes())}`;
  }

  /**
   * Converte entrada numérica em número, aceitando pt-BR e en-US.
   *  'R$ 1.234,56' -> 1234.56 | '1,234.56' -> 1234.56 | '(12,50)' -> -12.5
   */
  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    if (v == null) return 0;
    let s = String(v).trim();
    if (!s) return 0;
    let negativo = false;
    if (/^\(.*\)$/.test(s)) { negativo = true; s = s.slice(1, -1); }
    s = s.replace(/R\$|BRL|US\$|\s|\u00a0/g, '');
    const temVirgula = s.includes(',');
    const temPonto = s.includes('.');
    if (temVirgula && temPonto) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (temVirgula) {
      s = s.replace(',', '.');
    } else if (temPonto && /^[-+]?\d{1,3}(\.\d{3})+$/.test(s)) {
      s = s.replace(/\./g, '');
    }
    s = s.replace(/[^0-9eE+\-.]/g, '');
    const n = parseFloat(s);
    if (!isFinite(n)) return 0;
    return negativo ? -n : n;
  }

  const round2 = (n) => Math.round((Number(n) + Number.EPSILON) * 100) / 100;
  const round3 = (n) => Math.round((Number(n) + Number.EPSILON) * 1000) / 1000;

  function serialParaData(n) {
    if (!(n >= 1 && n < 2958466)) return null;
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86400000);
    return isNaN(d) ? null : d;
  }

  /** Converte datas em texto, Date ou serial do Excel para 'AAAA-MM-DD'. */
  function parseDate(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date) return isNaN(v) ? '' : today(v);
    if (typeof v === 'number' && isFinite(v)) {
      if (global.XLSX && global.XLSX.SSF && global.XLSX.SSF.parse_date_code) {
        const p = global.XLSX.SSF.parse_date_code(v);
        if (p && p.y) return `${p.y}-${pad(p.m)}-${pad(p.d)}`;
      }
      const d = serialParaData(v);
      return d ? `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}` : '';
    }
    const s = String(v).trim();
    let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (m) return validaData(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
    if (m) {
      const ano = +m[3] < 100 ? 2000 + +m[3] : +m[3];
      return validaData(ano, +m[2], +m[1]);
    }
    const d = new Date(s);
    return isNaN(d) ? '' : today(d);
  }
  function validaData(a, m, d) {
    if (!(a >= 1900 && a <= 2200) || !(m >= 1 && m <= 12) || !(d >= 1 && d <= 31)) return '';
    const dt = new Date(a, m - 1, d);
    if (dt.getFullYear() !== a || dt.getMonth() !== m - 1 || dt.getDate() !== d) return '';
    return `${a}-${pad(m)}-${pad(d)}`;
  }

  function normalizeHeader(h) {
    return String(h == null ? '' : h)
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .toLowerCase().trim().replace(/[\s_\-/]+/g, ' ');
  }

  /* ---------- estado vazio / demonstração ---------- */
  function defaultConfig() {
    return { empresa: 'Minha Empresa', moeda: 'R$', estoqueMinimoPadrao: 5, atualizadoEm: '' };
  }
  function emptyState() {
    return {
      version: SCHEMA_VERSION,
      produtos: [],
      movimentacoes: [],
      config: defaultConfig(),
      meta: { criadoEm: nowStamp(), origem: 'novo', atualizadoEm: '' },
    };
  }

  function mulberry32(a) {
    return function () {
      a |= 0; a = (a + 0x6D2B79F5) | 0;
      let t = Math.imul(a ^ (a >>> 15), 1 | a);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  function demoState() {
    const s = emptyState();
    s.meta = { criadoEm: nowStamp(), origem: 'exemplo', atualizadoEm: '' };
    s.config = { empresa: 'Distribuidora Exemplo Ltda.', moeda: 'R$', estoqueMinimoPadrao: 5, atualizadoEm: '' };
    const prods = [
      ['ELT-001', 'Fone Bluetooth Pro', 'Eletrônicos', 'UN', 24.9, 189.9, 18, 40, 'TechSound'],
      ['ELT-002', 'Caixa de Som Portátil', 'Eletrônicos', 'UN', 31.5, 229.9, 9, 30, 'TechSound'],
      ['ELT-003', 'Carregador USB-C 30W', 'Eletrônicos', 'UN', 12.4, 99.9, 3, 50, 'VoltMax'],
      ['ELT-004', 'Teclado Mecânico ABNT2', 'Eletrônicos', 'UN', 98.0, 399.0, 12, 15, 'KeyLab'],
      ['ELT-005', 'Mouse Sem Fio Ergonômico', 'Eletrônicos', 'UN', 22.75, 149.9, 0, 25, 'KeyLab'],
      ['ACX-001', 'Cabo HDMI 2.1 (2m)', 'Acessórios', 'UN', 9.9, 49.9, 60, 100, 'LinkPro'],
      ['ACX-002', 'Hub USB 4 Portas', 'Acessórios', 'UN', 34.2, 179.9, 14, 20, 'LinkPro'],
      ['ACX-003', 'Suporte Notebook Alumínio', 'Acessórios', 'UN', 27.6, 159.9, 22, 10, 'ErgoDesk'],
      ['ACX-004', 'Mousepad XL Preto', 'Acessórios', 'UN', 6.5, 39.9, 45, 50, 'ErgoDesk'],
      ['ACX-005', 'Adaptador HDMI x VGA', 'Acessórios', 'UN', 8.1, 45.9, 5, 30, 'LinkPro'],
      ['PAP-001', 'Papel A4 500 folhas', 'Papelaria', 'RES', 16.9, 34.9, 120, 80, 'PapelFino'],
      ['PAP-002', 'Caneta Esferográfica Azul (cx 12)', 'Papelaria', 'CX', 18.3, 44.9, 8, 25, 'PapelFino'],
      ['PAP-003', 'Post-it Notes 76x76', 'Papelaria', 'UN', 4.4, 14.9, 33, 40, 'PapelFino'],
      ['LIM-001', 'Detergente Neutro 500ml', 'Limpeza', 'UN', 3.19, 8.9, 72, 60, 'Dona Limpa'],
      ['LIM-002', 'Álcool Isopropílico 1L', 'Limpeza', 'UN', 11.9, 29.9, 16, 20, 'Dona Limpa'],
      ['LIM-003', 'Pano Microfibra (pacote 5)', 'Limpeza', 'PCT', 7.4, 24.9, 2, 15, 'Dona Limpa'],
      ['ORG-001', 'Organizador de Mesa', 'Organização', 'UN', 21.3, 119.9, 11, 12, 'ErgoDesk'],
      ['ORG-002', 'Gaveteiro Acrílico', 'Organização', 'UN', 39.0, 199.9, 6, 8, 'ErgoDesk'],
      ['ELT-006', 'Webcam Full HD 1080p', 'Eletrônicos', 'UN', 58.8, 279.9, 7, 12, 'VisionCam'],
      ['ELT-007', 'Estabilizador 300VA', 'Eletrônicos', 'UN', 52.0, 219.9, 19, 10, 'VoltMax'],
    ];
    const leadPorFornecedor = { TechSound: 7, VoltMax: 10, KeyLab: 12, LinkPro: 7, ErgoDesk: 8, PapelFino: 5, DonaLimpa: 4, VisionCam: 9 };
    for (const p of prods) {
      s.produtos.push({
        id: uid('p'), sku: p[0], nome: p[1], categoria: p[2], unidade: p[3],
        custo: p[4], preco: p[5], minimo: p[7], fornecedor: p[8], local: '', obs: '', img: '',
        leadTime: leadPorFornecedor[p[8]] || 7, seguranca: Math.round(p[7] * 0.2),
        codBarras: '', ativo: true, criadoEm: today(),
      });
    }
    const rnd = mulberry32(42);
    const hoje = new Date();
    const isoDia = (offset) => {
      const dt = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() - offset);
      return today(dt);
    };
    const zerados = new Set([5]);
    const baixos = new Set([1, 4, 9, 15]);
    const push = (p, data, tipo, qtd, extra) => s.movimentacoes.push(Object.assign({
      id: uid('m'), data, tipo, produtoId: p.id, qtd, custo: p.custo, preco: 0,
      motivo: '', doc: '', obs: '', criadoEm: data + ' 09:00:00', origem: 'exemplo',
    }, extra));

    prods.forEach((row, i) => {
      const p = s.produtos[i];
      const minimo = Math.max(1, row[7]);
      const perfil = zerados.has(i) ? 'zerado' : baixos.has(i) ? 'baixo' : 'ok';
      const alvo = perfil === 'zerado' ? 0
        : perfil === 'baixo' ? Math.max(1, Math.round(minimo * (0.35 + rnd() * 0.3)))
        : Math.round(minimo * (1.7 + rnd() * 1.5)) + 2;
      const vendas = Math.max(6, Math.round((minimo + alvo) * (perfil === 'ok' ? 1.1 + rnd() * 0.8 : 1.4 + rnd() * 0.7)));
      const repor = perfil !== 'zerado' && rnd() < 0.6 ? Math.max(2, Math.round(minimo * (0.5 + rnd() * 0.7))) : 0;
      const inicial = Math.max(1, alvo + vendas - repor);

      push(p, isoDia(89), MOV.ENTRADA, inicial, { motivo: 'Saldo inicial', doc: 'INV-0001', preco: 0 });

      const eventos = Math.max(1, Math.min(Math.round(vendas / 2), 60, vendas));
      let restante = vendas;
      for (let e = 0; e < eventos; e++) {
        const falta = eventos - e;
        const q = e === eventos - 1 ? restante
          : Math.max(1, Math.min(restante - (falta - 1), Math.round((vendas / eventos) * (0.45 + rnd() * 1.15))));
        restante -= q;
        const dia = Math.max(1, Math.round(88 - (e + rnd() * 0.85) * (87 / eventos)));
        const desconto = rnd() < 0.18;
        push(p, isoDia(dia), MOV.SAIDA, q, {
          preco: desconto ? round2(p.preco * 0.92) : p.preco,
          motivo: desconto ? 'Venda promocional' : 'Venda',
          doc: 'PD-' + (1000 + Math.floor(rnd() * 8999)),
        });
      }
      if (repor) push(p, isoDia(6 + Math.floor(rnd() * 30)), MOV.ENTRADA, repor, { motivo: 'Compra', doc: 'NF-' + (10000 + Math.floor(rnd() * 9000)) });
    });
    s.movimentacoes.sort((a, b) => (a.data || '').localeCompare(b.data || ''));
    return s;
  }

  /* ---------- normalização ---------- */
  /** Garante um estado íntegro, descartando registros inválidos e órfãos. */
  function normalizeState(input) {
    const out = emptyState();
    if (!input || typeof input !== 'object') return out;

    const vistos = new Set();
    const produtos = Array.isArray(input.produtos) ? input.produtos : [];
    for (const bruto of produtos) {
      if (!bruto || typeof bruto !== 'object') continue;
      const p = {
        id: String(bruto.id || uid('p')),
        sku: clamp(bruto.sku, LIMITES.sku).trim(),
        nome: clamp(bruto.nome, LIMITES.nome).trim(),
        categoria: clamp(bruto.categoria, LIMITES.categoria).trim() || 'Geral',
        unidade: (clamp(bruto.unidade, LIMITES.unidade).trim().toUpperCase()) || 'UN',
        custo: Math.max(0, num(bruto.custo)),
        preco: Math.max(0, num(bruto.preco)),
        minimo: Math.max(0, num(bruto.minimo)),
        fornecedor: clamp(bruto.fornecedor, LIMITES.fornecedor).trim(),
        leadTime: bruto.leadTime == null || bruto.leadTime === '' ? 7 : Math.min(LIMITES.leadTime, Math.max(0, Math.round(num(bruto.leadTime)))),
        seguranca: Math.min(LIMITES.seguranca, Math.max(0, num(bruto.seguranca))),
        local: clamp(bruto.local, LIMITES.local).trim(),
        obs: clamp(bruto.obs, LIMITES.obs).trim(),
        img: imagemValida(bruto.img),
        codBarras: clamp(bruto.codBarras, 40).trim(),
        ativo: bruto.ativo !== false,
        criadoEm: parseDate(bruto.criadoEm) || today(),
      };
      if (!p.nome && !p.sku) continue;
      if (!p.nome) p.nome = p.sku;
      if (vistos.has(p.id)) p.id = uid('p');
      vistos.add(p.id);
      out.produtos.push(p);
    }

    out.config = Object.assign(defaultConfig(), sanitizeConfig(input.config));
    out.meta = Object.assign(out.meta, input.meta && typeof input.meta === 'object' ? {
      criadoEm: clamp(input.meta.criadoEm, 30) || out.meta.criadoEm,
      origem: clamp(input.meta.origem, 20) || out.meta.origem,
      atualizadoEm: clamp(input.meta.atualizadoEm, 30),
    } : {});

    const movs = Array.isArray(input.movimentacoes) ? input.movimentacoes : (Array.isArray(input.movimentos) ? input.movimentos : []);
    const idsValidos = new Set(out.produtos.map((p) => p.id));
    const movIds = new Set();
    for (const bruto of movs) {
      if (!bruto || typeof bruto !== 'object') continue;
      const produtoId = String(bruto.produtoId || '');
      if (!idsValidos.has(produtoId)) continue;
      const tipo = MOV_LABEL[bruto.tipo] ? bruto.tipo : MOV.SAIDA;
      const brutoQtd = num(bruto.qtd);
      const qtd = tipo === MOV.AJUSTE ? round3(brutoQtd) : Math.abs(round3(brutoQtd));
      if (!qtd && tipo !== MOV.AJUSTE) continue;
      let id = String(bruto.id || uid('m'));
      if (movIds.has(id)) id = uid('m');
      movIds.add(id);
      out.movimentacoes.push({
        id,
        data: parseDate(bruto.data) || today(),
        tipo,
        produtoId,
        qtd,
        custo: Math.max(0, num(bruto.custo)),
        preco: Math.max(0, num(bruto.preco)),
        motivo: clamp(bruto.motivo, LIMITES.motivo).trim() || MOV_LABEL[tipo],
        doc: clamp(bruto.doc, LIMITES.doc).trim(),
        obs: clamp(bruto.obs, LIMITES.obs).trim(),
        criadoEm: clamp(bruto.criadoEm, 30) || '',
        origem: clamp(bruto.origem, 20) || '',
      });
    }
    out.movimentacoes.sort((a, b) => (a.data || '').localeCompare(b.data || '') || (a.criadoEm || '').localeCompare(b.criadoEm || ''));
    out.version = SCHEMA_VERSION;
    return out;
  }

  function sanitizeConfig(c) {
    if (!c || typeof c !== 'object') return {};
    return {
      empresa: clamp(c.empresa, 60).trim() || 'Minha Empresa',
      moeda: 'R$',
      estoqueMinimoPadrao: Math.max(0, num(c.estoqueMinimoPadrao)),
      atualizadoEm: clamp(c.atualizadoEm, 30),
    };
  }

  /* ---------- persistência ---------- */
  function load() {
    try {
      const raw = global.localStorage.getItem(STORE_KEY);
      if (!raw) return null;
      return normalizeState(JSON.parse(raw));
    } catch (e) {
      console.warn('Falha ao carregar dados locais', e);
      return null;
    }
  }
  /** @returns {{ok:boolean,erro?:string}} */
  function save(state) {
    try {
      state.meta = state.meta || {};
      state.meta.atualizadoEm = nowStamp();
      global.localStorage.setItem(STORE_KEY, JSON.stringify(state));
      return { ok: true };
    } catch (e) {
      const cheio = e && (e.name === 'QuotaExceededError' || e.code === 22);
      console.warn('Falha ao salvar', e);
      return { ok: false, erro: cheio ? 'Armazenamento cheio. Exporte um backup e remova dados antigos.' : 'Não foi possível salvar neste navegador.' };
    }
  }
  function clearStorage() { try { global.localStorage.removeItem(STORE_KEY); } catch (e) { /* ignore */ } }
  function hasSaved() { try { return !!global.localStorage.getItem(STORE_KEY); } catch (e) { return false; } }

  /* ---------- motor de catálogo ---------- */
  const deltaDe = (m) => (m.tipo === MOV.ENTRADA ? m.qtd : m.tipo === MOV.SAIDA ? -m.qtd : m.qtd);

  /** Saldo por produto em passada única (sem ordenar). */
  function saldoPorProduto(state) {
    const saldo = new Map();
    const ultima = new Map();
    const custoUlt = new Map();
    for (const m of state.movimentacoes) {
      saldo.set(m.produtoId, (saldo.get(m.produtoId) || 0) + deltaDe(m));
      if (m.tipo === MOV.ENTRADA && m.custo > 0) custoUlt.set(m.produtoId, m.custo);
      const u = ultima.get(m.produtoId);
      if (!u || (m.data || '') >= (u.data || '')) ultima.set(m.produtoId, m);
    }
    return { saldo, ultima, custoUlt };
  }

  /** Lista de produtos com saldo calculado (até a data 'ate', inclusive). */
  function catalogo(state, ate) {
    const { saldo, ultima, custoUlt } = saldoPorProduto(state);
    return state.produtos.map((p) => {
      let q = round3(saldo.get(p.id) || 0);
      if (ate) {
        q = 0;
        for (const m of state.movimentacoes) {
          if (m.produtoId === p.id && m.data <= ate) q += deltaDe(m);
        }
        q = round3(q);
      }
      const custo = p.custo > 0 ? p.custo : (custoUlt.get(p.id) || 0);
      const minimo = p.minimo > 0 ? p.minimo : num(state.config && state.config.estoqueMinimoPadrao);
      let status = 'ok';
      if (q <= 0) status = 'zerado';
      else if (q <= minimo) status = 'baixo';
      return Object.assign({}, p, {
        saldo: q,
        custo,
        minimo,
        status,
        valorCusto: round2(q * custo),
        valorVenda: round2(q * p.preco),
        ultimaMov: (ultima.get(p.id) || {}).data || '',
      });
    });
  }

  function somarDiasISO(isoData, dias) {
    const [a, m, d] = String(isoData || today()).split('-').map(Number);
    const dt = new Date(a, m - 1, d + (Number(dias) || 0));
    return today(dt);
  }

  /**
   * Plano de compras: média de saídas, prazo do fornecedor, estoque de segurança,
   * ponto de pedido, sugestão de compra e datas de pedido/entrega.
   * ponto = max(mínimo, consumo/dia × prazo + segurança)
   * alvo  = max(mínimo × 2, consumo/dia × (prazo + 30) + segurança)
   */
  function planoCompras(state, dias) {
    const janela = Math.max(1, Math.round(num(dias) || 30));
    const hoje = today();
    const inicio = somarDiasISO(hoje, -(janela - 1));
    const consumo = new Map();
    for (const m of state.movimentacoes) {
      if (m.tipo !== MOV.SAIDA || !m.data || m.data < inicio || m.data > hoje) continue;
      consumo.set(m.produtoId, (consumo.get(m.produtoId) || 0) + m.qtd);
    }
    const linhas = catalogo(state).map((p) => {
      const total = consumo.get(p.id) || 0;
      const media = total / janela;
      const lead = Math.max(0, Math.round(num(p.leadTime)));
      const seg = Math.max(0, num(p.seguranca));
      const ponto = round3(Math.max(p.minimo, media * lead + seg));
      const alvo = Math.max(p.minimo * 2, media * (lead + 30) + seg);
      const comprar = ponto > 0 && p.saldo <= ponto ? Math.max(0, Math.ceil(alvo - p.saldo)) : 0;
      const status = comprar > 0 ? (p.saldo <= 0 ? 'ruptura' : 'comprar')
        : (ponto > 0 && p.saldo <= ponto * 1.2 ? 'atencao' : 'ok');
      const pedirEm = comprar > 0 ? hoje
        : (media > 0 && p.saldo > ponto ? somarDiasISO(hoje, Math.ceil((p.saldo - ponto) / media)) : '');
      return Object.assign({}, p, {
        consumo: round3(total),
        mediaDiaria: round3(media),
        leadTime: lead,
        seguranca: seg,
        ponto: ponto,
        alvo: round3(alvo),
        comprar: comprar,
        custoCompra: round2(comprar * p.custo),
        pedirEm: pedirEm,
        entregaEm: pedirEm ? somarDiasISO(pedirEm, lead) : '',
        diasCobertura: media > 0 ? Math.max(0, Math.floor(p.saldo / media)) : null,
        urgencia: status,
      });
    });
    const peso = { ruptura: 0, comprar: 1, atencao: 2, ok: 3 };
    return linhas.sort((a, b) => peso[a.urgencia] - peso[b.urgencia] ||
      (a.saldo - a.ponto) - (b.saldo - b.ponto) ||
      a.nome.localeCompare(b.nome));
  }

  function withSaldos(state, rows) {
    const { saldo } = saldoPorProduto(state);
    return rows.map((r) => Object.assign({}, r, { saldo: round3(saldo.get(r.id) || 0) }));
  }

  /** Estatísticas rápidas para a interface (uma passada). */
  function resumo(state) {
    const cat = catalogo(state);
    const r = { produtos: cat.length, unidades: 0, valorCusto: 0, valorVenda: 0, baixo: 0, zerado: 0, categorias: 0 };
    const cats = new Set();
    for (const p of cat) {
      r.unidades += p.saldo;
      r.valorCusto += p.valorCusto;
      r.valorVenda += p.valorVenda;
      if (p.status === 'baixo') r.baixo++;
      else if (p.status === 'zerado') r.zerado++;
      cats.add(p.categoria);
    }
    r.unidades = round3(r.unidades);
    r.valorCusto = round2(r.valorCusto);
    r.valorVenda = round2(r.valorVenda);
    r.categorias = cats.size;
    return r;
  }

  /* ---------- importação de planilhas externas ---------- */
  const COLS = {
    sku: ['sku', 'codigo', 'cod', 'codigo sku', 'referencia', 'ref', 'cod produto'],
    nome: ['produto', 'nome', 'descricao', 'nome do produto', 'item', 'nome produto', 'descricao do produto'],
    categoria: ['categoria', 'grupo', 'tipo', 'secao'],
    unidade: ['unidade', 'un', 'unid', 'unidades', 'um', 'medida'],
    custo: ['custo', 'custo unitario', 'preco de custo', 'preco custo', 'valor compra', 'custo unit'],
    preco: ['preco', 'preco de venda', 'preco venda', 'valor venda', 'preco unitario', 'venda'],
    estoque: ['estoque', 'quantidade', 'qtd', 'saldo', 'estoque atual', 'qtd estoque', 'quantidade estoque'],
    minimo: ['estoque minimo', 'minimo', 'min', 'estoque min'],
    leadTime: ['prazo', 'prazo entrega', 'prazo de entrega', 'lead time', 'dias entrega'],
    seguranca: ['seguranca', 'estoque seguranca', 'estoque de seguranca'],
    fornecedor: ['fornecedor', 'marca', 'fabricante'],
    codBarras: ['codigo barras', 'cod barras', 'ean', 'gtin', 'barras'],
  };
  function mapHeader(headers) {
    const map = {};
    headers.forEach((h, i) => {
      const n = normalizeHeader(h);
      if (!n) return;
      for (const key of Object.keys(COLS)) {
        if (map[key] != null) continue;
        if (COLS[key].some((c) => n === c || n.startsWith(c + ' '))) {
          map[key] = i;
          return;
        }
      }
    });
    return map;
  }

  /** Lê o resumo da importação (sem alterar o estado). */
  function previewImport(rows, map) {
    const res = { itens: [], ignoradas: 0, erros: [] };
    rows.forEach((r, idx) => {
      const get = (k) => (map[k] != null ? r[map[k]] : undefined);
      const nome = String(get('nome') == null ? '' : get('nome')).trim();
      const sku = String(get('sku') == null ? '' : get('sku')).trim();
      if (!nome && !sku) { res.ignoradas++; return; }
      if (!nome) { res.erros.push('Linha ' + (idx + 2) + ': produto sem nome'); return; }
      res.itens.push({
        linha: idx + 2, sku, nome,
        categoria: String(get('categoria') || '').trim(),
        unidade: String(get('unidade') || 'UN').trim(),
        custo: num(get('custo')), preco: num(get('preco')),
        estoque: num(get('estoque')),
        minimo: get('minimo') === undefined || get('minimo') === '' ? '' : num(get('minimo')),
        leadTime: get('leadTime') === undefined || get('leadTime') === '' ? '' : Math.min(365, Math.max(0, Math.round(num(get('leadTime'))))),
        seguranca: get('seguranca') === undefined || get('seguranca') === '' ? '' : Math.max(0, num(get('seguranca'))),
        fornecedor: String(get('fornecedor') || '').trim(),
        local: String(get('local') || '').trim(),
        obs: String(get('obs') || '').trim(),
        codBarras: String(get('codBarras') || '').trim(),
      });
    });
    return res;
  }

  global.Estoque = {
    STORE_KEY, SCHEMA_VERSION, MOV, MOV_LABEL, LIMITES,
    today, nowStamp, fileStamp, num, round2, round3, parseDate, normalizeHeader, clamp,
    emptyState, demoState, defaultConfig,
    load, save, clearStorage, hasSaved, normalizeState, sanitizeConfig,
    catalogo, resumo, withSaldos, saldoPorProduto, deltaDe, planoCompras, somarDiasISO,
    COLS, mapHeader, previewImport, uid,
  };
})(typeof window !== 'undefined' ? window : globalThis);