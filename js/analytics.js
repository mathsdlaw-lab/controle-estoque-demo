/* ============================================================
   analytics.js — indicadores puros (sem DOM), testáveis
   Depende de: store.js
   ============================================================ */
(function (global) {
  'use strict';
  const E = global.Estoque;

  const DIA_MS = 86400000;
  const iso = (d) => E.today(d);
  function somaDias(isoData, dias) {
    const [a, m, d] = isoData.split('-').map(Number);
    return new Date(a, m - 1, d + dias);
  }
  function faixa(dias, ref) {
    const fim = ref ? new Date(ref) : new Date();
    const ini = new Date(fim.getFullYear(), fim.getMonth(), fim.getDate() - (dias - 1));
    return { ini: iso(ini), fim: iso(fim), iniDate: ini, fimDate: fim };
  }
  const delta = (m) => E.deltaDe(m);

  /** Movimentações dos últimos N dias (inclusive hoje), mais recentes primeiro. */
  function movsNoPeriodo(state, dias) {
    const { ini, fim } = faixa(dias);
    return state.movimentacoes.filter((m) => m.data >= ini && m.data <= fim);
  }

  /** Série diária de entradas e saídas (unidades). */
  function fluxoDiario(state, dias) {
    const labels = [], entradas = [], saidas = [], chaves = [];
    const hoje = new Date();
    for (let i = dias - 1; i >= 0; i--) {
      const d = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() - i);
      chaves.push(iso(d));
      labels.push(`${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}`);
      entradas.push(0); saidas.push(0);
    }
    const idx = new Map(chaves.map((k, i) => [k, i]));
    for (const m of state.movimentacoes) {
      const i = idx.get(m.data);
      if (i === undefined) continue;
      const d = delta(m);
      if (d >= 0) entradas[i] += d; else saidas[i] += -d;
    }
    return { labels, entradas, saidas, chaves };
  }

  /** Receita estimada por categoria no período (saídas x preço). */
  function receitaCategoria(state, dias) {
    const cat = E.catalogo(state);
    const porId = new Map(cat.map((p) => [p.id, p]));
    const acc = new Map();
    for (const m of movsNoPeriodo(state, dias)) {
      if (m.tipo !== E.MOV.SAIDA) continue;
      const p = porId.get(m.produtoId);
      if (!p) continue;
      const preco = m.preco > 0 ? m.preco : p.preco;
      const atual = acc.get(p.categoria) || { label: p.categoria, value: 0, unidades: 0 };
      atual.value += m.qtd * preco;
      atual.unidades += m.qtd;
      acc.set(p.categoria, atual);
    }
    return [...acc.values()]
      .map((x) => Object.assign(x, { value: E.round2(x.value) }))
      .sort((a, b) => b.value - a.value);
  }

  /** Produtos mais vendidos no período. */
  function topProdutos(state, dias, limite) {
    const cat = E.catalogo(state);
    const porId = new Map(cat.map((p) => [p.id, p]));
    const acc = new Map();
    for (const m of movsNoPeriodo(state, dias)) {
      if (m.tipo !== E.MOV.SAIDA) continue;
      const p = porId.get(m.produtoId);
      if (!p) continue;
      const atual = acc.get(p.id) || { id: p.id, nome: p.nome, sku: p.sku, categoria: p.categoria, unidade: p.unidade, qtd: 0, receita: 0 };
      atual.qtd += m.qtd;
      atual.receita += m.qtd * (m.preco > 0 ? m.preco : p.preco);
      acc.set(p.id, atual);
    }
    return [...acc.values()]
      .map((x) => Object.assign(x, { receita: E.round2(x.receita) }))
      .sort((a, b) => b.qtd - a.qtd)
      .slice(0, limite || 10);
  }

  /** Classificação ABC pelo valor de estoque (custo). */
  function curvaABC(cat) {
    const total = cat.reduce((a, p) => a + Math.max(0, p.valorCusto), 0);
    const ordenado = cat.slice().sort((a, b) => b.valorCusto - a.valorCusto);
    let acumulado = 0;
    const classes = { A: { itens: [], valor: 0 }, B: { itens: [], valor: 0 }, C: { itens: [], valor: 0 } };
    const linhas = ordenado.map((p) => {
      acumulado += Math.max(0, p.valorCusto);
      const fracao = total ? acumulado / total : 1;
      const classe = fracao <= 0.8 ? 'A' : fracao <= 0.95 ? 'B' : 'C';
      classes[classe].itens.push(p.id);
      classes[classe].valor += Math.max(0, p.valorCusto);
      return Object.assign({}, p, { abc: classe, fracaoAcumulada: fracao });
    });
    return { total: E.round2(total), linhas, classes };
  }

  /** Consumo médio diário e dias até a ruptura. */
  function previsao(state, dias) {
    const span = dias || 30;
    const cat = E.catalogo(state);
    const consumo = new Map();
    for (const m of movsNoPeriodo(state, span)) {
      if (m.tipo !== E.MOV.SAIDA) continue;
      consumo.set(m.produtoId, (consumo.get(m.produtoId) || 0) + m.qtd);
    }
    return cat.map((p) => {
      const total = consumo.get(p.id) || 0;
      const media = total / span;
      const dias2 = media > 0 ? p.saldo / media : null;
      return {
        id: p.id, nome: p.nome, sku: p.sku, unidade: p.unidade, saldo: p.saldo, minimo: p.minimo,
        consumo: E.round3(total), mediaDiaria: E.round3(media),
        diasRestantes: dias2 == null ? null : Math.max(0, Math.floor(dias2)),
        rupturaEm: dias2 == null ? '' : iso(somaDias(E.today(), Math.max(0, Math.floor(dias2)))),
        criticidade: dias2 == null ? 0 : 1 / Math.max(dias2, 0.5),
      };
    }).sort((a, b) => {
      const ca = a.diasRestantes == null ? 9999 : a.diasRestantes;
      const cb = b.diasRestantes == null ? 9999 : b.diasRestantes;
      return ca - cb;
    });
  }

  /** Totais por mês (entradas, saídas e receita). */
  function resumoMensal(state, meses) {
    const n = meses || 6;
    const cat = E.catalogo(state);
    const porId = new Map(cat.map((p) => [p.id, p]));
    const hoje = new Date();
    const chaves = [];
    for (let i = n - 1; i >= 0; i--) {
      const d = new Date(hoje.getFullYear(), hoje.getMonth() - i, 1);
      chaves.push(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`);
    }
    const mapa = new Map(chaves.map((k) => [k, { mes: k, entradas: 0, saidas: 0, receita: 0, perdas: 0 }]));
    for (const m of state.movimentacoes) {
      const k = (m.data || '').slice(0, 7);
      const item = mapa.get(k);
      if (!item) continue;
      if (m.tipo === E.MOV.ENTRADA) item.entradas += m.qtd;
      else if (m.tipo === E.MOV.SAIDA) {
        item.saidas += m.qtd;
        const p = porId.get(m.produtoId);
        item.receita += m.qtd * (m.preco > 0 ? m.preco : p ? p.preco : 0);
      } else if (m.qtd < 0) item.perdas += -m.qtd;
    }
    return chaves.map((k) => {
      const x = mapa.get(k);
      const [ano, mes] = k.split('-');
      return Object.assign(x, { label: `${mes}/${ano}`, receita: E.round2(x.receita) });
    });
  }

  /** KPIs consolidados para o painel. */
  function kpis(state, dias) {
    const span = dias || 30;
    const r = E.resumo(state);
    const fluxo = fluxoDiario(state, span);
    const entradas = fluxo.entradas.reduce((a, b) => a + b, 0);
    const saidas = fluxo.saidas.reduce((a, b) => a + b, 0);
    const receita = receitaCategoria(state, 90).reduce((a, x) => a + x.value, 0);
    const vendidos = E.catalogo(state).filter((p) => p.saldo > 0).length;
    return {
      produtos: r.produtos,
      unidades: r.unidades,
      valorCusto: r.valorCusto,
      valorVenda: r.valorVenda,
      baixo: r.baixo,
      zerado: r.zerado,
      alertas: r.baixo + r.zerado,
      categorias: r.categorias,
      entradas, saidas,
      receita90: E.round2(receita),
      comSaldo: vendidos,
      cobertura: r.unidades > 0 ? r.valorCusto / r.unidades : 0,
    };
  }

  global.Analytics = { fluxoDiario, receitaCategoria, topProdutos, curvaABC, previsao, resumoMensal, kpis, movsNoPeriodo, faixa };
})(typeof window !== 'undefined' ? window : globalThis);