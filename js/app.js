/* ============================================================
   app.js — estado, rotas, telas e interações
   Depende de: store.js, analytics.js, charts.js, import.js, excel.js
   ============================================================ */
(function () {
  'use strict';

  const E = window.Estoque;
  const A = window.Analytics;
  const C = window.Charts;
  const IMP = window.Importar;

  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
  const esc = C.esc;
  const fmt = C.fmtMoney;
  const fmt2 = C.fmtMoneyFull;
  const int = C.fmtInt;
  const compact = C.fmtCompact;

  const TITULOS = {
    dashboard: ['Painel geral', 'Visão consolidada do seu estoque'],
    produtos: ['Produtos', 'Cadastro, saldos e valores'],
    movimentacoes: ['Movimentações', 'Entradas, saídas e ajustes'],
    compras: ['Plano de compras', 'O que comprar, quanto e quando'],
    relatorios: ['Relatórios & Excel', 'Análises e integração com planilhas'],
  };

  const state = {
    db: null,
    view: 'dashboard',
    dias: 30,
    busca: '',
    fCategoria: '',
    fStatus: '',
    mTipo: '',
    mDe: '',
    mAte: '',
    cBusca: '',
    cStatus: 'falta',
    ordem: { chave: 'nome', dir: 1 },
    limiteMovs: 200,
  };

  /* ================= persistência ================= */
  let saveTimer = null, dirty = false, falhouSalvar = false;

  function setSync(txt, erro) {
    $$('#syncText').forEach((n) => (n.textContent = txt));
    const box = $('.sync');
    if (box) { box.classList.toggle('saving', !erro && txt !== 'Salvo automaticamente'); box.classList.toggle('error', !!erro); }
  }

  function commit(opts) {
    dirty = true;
    setSync('Salvando...');
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => flush(), opts && opts.immediate ? 0 : 380);
  }

  function flush() {
    const r = E.save(state.db);
    dirty = false;
    falhouSalvar = !r.ok;
    if (!r.ok) {
      setSync('Erro ao salvar', true);
      toast('Não foi possível salvar', r.erro, 'err');
    } else {
      const h = new Date();
      setSync('Salvo às ' + String(h.getHours()).padStart(2, '0') + ':' + String(h.getMinutes()).padStart(2, '0'));
    }
    atualizarRodape();
  }

  window.addEventListener('beforeunload', (e) => {
    if (dirty) flush();
    if (falhouSalvar) { e.preventDefault(); e.returnValue = ''; }
  });

  /* ================= utilidades de UI ================= */
  function el(tag, attrs, html) {
    const n = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach((k) => n.setAttribute(k, attrs[k]));
    if (html != null) n.innerHTML = html;
    return n;
  }

  function toast(titulo, sub, kind, acao) {
    const wrap = $('#toasts');
    if (!wrap) return;
    const box = el('div', { class: 'toast' + (kind ? ' ' + kind : ''), role: 'status' });
    box.innerHTML = '<div class="t-ico">' + (kind === 'err' ? '!' : kind === 'warn' ? '!' : '✓') + '</div>' +
      '<div class="t-txt"><strong>' + esc(titulo) + '</strong>' + (sub ? '<span>' + esc(sub) + '</span>' : '') + '</div>';
    let timer;
    const fechar = () => {
      box.style.opacity = '0';
      box.style.transition = 'opacity .22s';
      setTimeout(() => box.remove(), 240);
    };
    if (acao) {
      const b = el('button', { class: 't-action', type: 'button' }, esc(acao.label));
      b.onclick = () => { clearTimeout(timer); fechar(); acao.onClick(); };
      box.appendChild(b);
    }
    wrap.appendChild(box);
    timer = setTimeout(fechar, acao ? 7000 : 3600);
    return box;
  }

  let modalAberto = null;

  function modal(titulo, sub, corpo, rodape, opts) {
    const o = opts || {};
    const scrim = el('div', { class: 'modal-scrim' + (o.wide ? ' wide' : ''), role: 'presentation' });
    scrim.innerHTML = '<div class="modal' + (o.wide ? ' wide' : '') + '" role="dialog" aria-modal="true" aria-label="' + esc(titulo) + '">' +
      '<div class="modal-h"><div><h2>' + esc(titulo) + '</h2>' + (sub ? '<p>' + esc(sub) + '</p>' : '') + '</div>' +
      '<button class="icon-btn" data-close type="button" aria-label="Fechar">✕</button></div>' +
      '<div class="modal-b">' + corpo + '</div>' +
      (rodape ? '<div class="modal-f">' + rodape + '</div>' : '') + '</div>';
    document.body.appendChild(scrim);
    document.body.classList.add('modal-open');
    void scrim.offsetWidth; // força o layout antes da transição
    scrim.classList.add('open');
    const anterior = document.activeElement;
    const close = (valor) => {
      if (scrim.dataset.closed) return;
      scrim.dataset.closed = '1';
      scrim.classList.remove('open');
      document.removeEventListener('keydown', onKey);
      setTimeout(() => {
        scrim.remove();
        const restantes = $$('.modal-scrim.open');
        modalAberto = restantes.length ? restantes[restantes.length - 1] : null;
        if (!modalAberto) document.body.classList.remove('modal-open');
        if (anterior && anterior.focus && document.contains(anterior)) anterior.focus();
      }, 190);
      if (o.onClose) o.onClose(valor);
    };
    const foco = () => $$('button, [href], input, select, textarea, [tabindex]:not([tabindex="-1"])', scrim).filter((n) => !n.disabled && n.offsetParent !== null);
    const onKey = (e) => {
      if (e.key === 'Escape') { e.stopPropagation(); close(); return; }
      if (e.key !== 'Tab') return;
      const lista = foco();
      if (!lista.length) return;
      const primeiro = lista[0], ultimo = lista[lista.length - 1];
      if (e.shiftKey && document.activeElement === primeiro) { e.preventDefault(); ultimo.focus(); }
      else if (!e.shiftKey && document.activeElement === ultimo) { e.preventDefault(); primeiro.focus(); }
    };
    document.addEventListener('keydown', onKey);
    scrim.addEventListener('click', (e) => { if (e.target === scrim || e.target.closest('[data-close]')) close(); });
    modalAberto = scrim;
    const caixa = scrim.querySelector('.modal');
    setTimeout(() => {
      if (o.noFocus) return;
      const alvo = caixa.querySelector('[autofocus]') || caixa.querySelector('input:not([type=hidden]), select, textarea') || caixa.querySelector('button.primary');
      if (alvo) { alvo.focus(); if (alvo.select && alvo.tagName === 'INPUT' && alvo.type !== 'date') alvo.select(); }
    }, 70);
    return { el: caixa, scrim, close };
  }

  function confirmar(titulo, texto, okLabel, perigo) {
    return new Promise((resolve) => {
      let respondeu = false;
      const fim = (v) => { if (!respondeu) { respondeu = true; resolve(v); } };
      const m = modal(titulo, '', '<p class="confirm-txt">' + texto + '</p>',
        '<button class="btn btn-outline" data-close type="button">Cancelar</button>' +
        '<button class="btn ' + (perigo ? 'btn-danger' : 'btn-primary') + '" data-ok type="button">' + esc(okLabel || 'Confirmar') + '</button>',
        { noFocus: true, onClose: () => fim(false) });
      m.el.querySelector('[data-ok]').onclick = () => { fim(true); m.close(); };
      setTimeout(() => { const b = m.el.querySelector('[data-ok]'); if (b) b.focus(); }, 80);
    });
  }

  /* ================= roteamento ================= */
  function go(view) {
    if (!TITULOS[view]) view = 'dashboard';
    state.view = view;
    $$('.view').forEach((s) => s.classList.toggle('active', s.id === 'view-' + view));
    $$('.nav-item').forEach((b) => b.classList.toggle('active', b.dataset.view === view));
    const t = TITULOS[view];
    if ($('#viewTitle')) $('#viewTitle').textContent = t[0];
    if ($('#viewSub')) $('#viewSub').textContent = t[1];
    if (location.hash !== '#' + view) history.replaceState(null, '', '#' + view);
    fecharDrawer();
    fecharMenu();
    render();
    const c = $('#content');
    if (c) c.scrollTop = 0;
  }

  function render() {
    if (!state.db) return;
    if (state.view === 'dashboard') renderDashboard();
    else if (state.view === 'produtos') renderProdutos();
    else if (state.view === 'movimentacoes') renderMovs();
    else if (state.view === 'compras') renderCompras();
    else renderRelatorios();
    atualizarRodape();
  }

  function atualizarRodape() {
    const r = E.resumo(state.db);
    if ($('#brandEmpresa')) $('#brandEmpresa').textContent = state.db.config.empresa || 'Minha Empresa';
    if ($('#navProdutos')) $('#navProdutos').textContent = String(r.produtos);
    const compras = E.planoCompras(state.db, 30).filter((p) => p.comprar > 0).length;
    if ($('#navCompras')) $('#navCompras').textContent = String(compras);
    const alerta = compras;
    const box = $('#sideAlert');
    if (box) {
      box.hidden = alerta === 0;
      if ($('#saCount')) $('#saCount').textContent = alerta + (alerta === 1 ? ' produto' : ' produtos');
    }
    const fab = $('#fab');
    if (fab) fab.hidden = !!modalAberto;
  }

  function fecharMenu() {
    const sb = $('#sidebar'), sc = $('#scrim');
    if (sb) sb.classList.remove('open');
    if (sc) sc.classList.remove('show');
  }

  /* ================= painel ================= */
  function plural(n, um, muitos) { return int(n) + ' ' + (Number(n) === 1 ? um : muitos); }

  /* ================= fotos de produto ================= */
  const IMG_LADO = 480, IMG_MAX_MB = 8;

  function iniciais(nome) {
    const ignorar = new Set(['de', 'da', 'do', 'das', 'dos', 'e', 'com', 'para', 'por', 'em']);
    const partes = String(nome || '').replace(/[^\p{L}\p{N}\s]/gu, ' ').trim().split(/\s+/)
      .filter((x) => x && !ignorar.has(x.toLowerCase()));
    if (!partes.length) return '?';
    if (partes.length === 1) return partes[0].slice(0, 2).toUpperCase();
    return (partes[0][0] + partes[1][0]).toUpperCase();
  }

  /** Recorta a imagem em quadrado, reduz para 480px e comprime em JPEG. */
  function arquivoImagem(file) {
    return new Promise((resolve, reject) => {
      if (!file) return reject(new Error('Nenhum arquivo selecionado.'));
      if (!/^image\/(jpeg|png|webp)$/.test(file.type)) return reject(new Error('Use uma imagem JPG, PNG ou WebP.'));
      if (file.size > IMG_MAX_MB * 1024 * 1024) return reject(new Error('A imagem tem mais de ' + IMG_MAX_MB + ' MB.'));
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(url);
        try {
          const lado = Math.min(img.naturalWidth, img.naturalHeight);
          const sx = (img.naturalWidth - lado) / 2, sy = (img.naturalHeight - lado) / 2;
          const c = document.createElement('canvas');
          c.width = c.height = IMG_LADO;
          const g = c.getContext('2d');
          g.fillStyle = '#ffffff';
          g.fillRect(0, 0, IMG_LADO, IMG_LADO);
          g.drawImage(img, sx, sy, lado, lado, 0, 0, IMG_LADO, IMG_LADO);
          resolve(c.toDataURL('image/jpeg', 0.82));
        } catch (e) { reject(new Error('Não foi possível processar a imagem.')); }
      };
      img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('Arquivo de imagem inválido.')); };
      img.src = url;
    });
  }

  /** Liga o seletor de foto do modal e devolve o data URL atual. */
  function ligarImagem(caixa, inicial) {
    let atual = inicial || '';
    const prev = caixa.querySelector('[data-img-prev]');
    const file = caixa.querySelector('[data-img-file]');
    const remover = caixa.querySelector('[data-img-clear]');
    const zona = caixa.querySelector('[data-img-pick]');
    const desenhar = () => {
      prev.innerHTML = atual
        ? '<img src="' + atual + '" alt="Prévia da foto do produto">'
        : '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="3" width="18" height="18" rx="3"/><circle cx="9" cy="9" r="2"/><path d="m21 15-4.5-4.5L6 21"/></svg>';
      prev.classList.toggle('has', !!atual);
      remover.hidden = !atual;
    };
    const usar = async (f) => {
      try { atual = await arquivoImagem(f); desenhar(); }
      catch (e) { toast('Imagem não adicionada', e.message, 'err'); }
    };
    caixa.querySelector('[data-img-choose]').onclick = () => file.click();
    file.onchange = () => { if (file.files[0]) usar(file.files[0]); file.value = ''; };
    remover.onclick = () => { atual = ''; desenhar(); };
    zona.addEventListener('dragover', (e) => { e.preventDefault(); zona.classList.add('over'); });
    zona.addEventListener('dragleave', () => zona.classList.remove('over'));
    zona.addEventListener('drop', (e) => { e.preventDefault(); zona.classList.remove('over'); usar(e.dataTransfer.files[0]); });
    caixa.addEventListener('paste', (e) => {
      const f = e.clipboardData && [...e.clipboardData.files].find((x) => /^image\//.test(x.type));
      if (f) { e.preventDefault(); usar(f); }
    });
    desenhar();
    return () => atual;
  }

  function kpiCard(rotulo, valor, sub, extra) {
    return '<div class="kpi"><div class="kpi-top"><span>' + esc(rotulo) + '</span>' + (extra || '') + '</div>' +
      '<strong class="kpi-val">' + valor + '</strong><small class="kpi-sub">' + sub + '</small></div>';
  }

  function brDataCurta(iso) {
    if (!iso) return '—';
    const [, m, d] = iso.split('-');
    return d + '/' + m;
  }

  function compraPill(u) {
    if (u === 'ruptura') return '<span class="pill red">Ruptura</span>';
    if (u === 'comprar') return '<span class="pill amber">Comprar</span>';
    if (u === 'atencao') return '<span class="pill blue">Atenção</span>';
    return '<span class="pill green">OK</span>';
  }

  function renderCompras() {
    const kpis = $('#kpisCompras');
    const box = $('#tabelaCompras');
    if (!kpis || !box) return;
    const plano = E.planoCompras(state.db, 30);
    const falta = plano.filter((p) => p.comprar > 0);
    if (!state.db.produtos.length) {
      kpis.innerHTML = '';
      box.innerHTML = vazio('Nenhum produto cadastrado', 'Cadastre produtos para o plano calcular o que comprar e quando.');
      return;
    }
    const rupturas = plano.filter((p) => p.urgencia === 'ruptura').length;
    const valor = falta.reduce((a, p) => a + p.custoCompra, 0);
    const coberturas = falta.filter((p) => p.diasCobertura != null).map((p) => p.diasCobertura);
    const cobertura = coberturas.length ? Math.round(coberturas.reduce((a, b) => a + b, 0) / coberturas.length) : null;
    const leads = plano.filter((p) => p.leadTime > 0).map((p) => p.leadTime);
    const leadMedio = leads.length ? Math.round(leads.reduce((a, b) => a + b, 0) / leads.length) : 0;
    kpis.innerHTML = [
      kpiCard('Comprar agora', int(falta.length), int(rupturas) + ' em ruptura', '<span class="kpi-ico amber">!</span>'),
      kpiCard('Valor do pedido', fmt(valor), 'a custo de reposição', '<span class="kpi-ico green">R$</span>'),
      kpiCard('Cobertura crítica', cobertura == null ? '—' : cobertura + ' dias', 'média dos itens em falta', '<span class="kpi-ico blue">≈</span>'),
      kpiCard('Prazo médio', leadMedio + ' dias', 'de entrega cadastrado', '<span class="kpi-ico violet">⏱</span>'),
    ].join('');

    const q = E.normalizeHeader(state.cBusca);
    let lista = plano.slice();
    if (state.cStatus === 'falta') lista = lista.filter((p) => p.comprar > 0);
    else if (state.cStatus === 'ruptura') lista = lista.filter((p) => p.urgencia === 'ruptura');
    else if (state.cStatus === 'atencao') lista = lista.filter((p) => p.urgencia === 'atencao');
    if (q) lista = lista.filter((p) => E.normalizeHeader(p.nome + ' ' + p.sku + ' ' + p.fornecedor).includes(q));
    if (!lista.length) {
      box.innerHTML = vazio(falta.length ? 'Nada neste filtro' : 'Nenhuma compra necessária', falta.length ? 'Ajuste a busca ou o filtro de urgência.' : 'Todos os produtos estão acima do ponto de pedido.');
      return;
    }
    box.innerHTML = '<table class="tbl tbl-buy"><thead><tr>' +
      '<th>Produto</th>' +
      '<th class="num">Saldo</th><th class="num col-cons">Consumo/dia</th><th class="num">Prazo</th>' +
      '<th class="num col-ponto">Ponto</th><th class="num">Sugestão</th><th class="num">Custo</th>' +
      '<th class="num col-date">Pedir até</th><th class="num col-date">Entrega</th><th>Status</th><th class="actions"></th></tr></thead><tbody>' +
      lista.map((p) => {
        const thumb = p.img
          ? '<span class="prod-thumb"><img src="' + p.img + '" alt="" loading="lazy" decoding="async"></span>'
          : '<span class="prod-thumb ph" aria-hidden="true">' + esc(iniciais(p.nome)) + '</span>';
        const pedir = p.pedirEm ? (p.pedirEm === E.today() ? 'Hoje' : brDataCurta(p.pedirEm)) : '—';
        return '<tr data-row="' + p.id + '">' +
          '<td><div class="prod-cell">' + thumb + '<span class="prod-name"><b>' + esc(p.nome) + '</b><small class="sku">' + esc(p.sku || 'sem SKU') + (p.fornecedor ? ' · ' + esc(p.fornecedor) : '') + '</small></span></div></td>' +
          '<td class="num strong ' + (p.saldo <= 0 ? 'neg' : '') + '">' + int(p.saldo) + ' <small class="unit">' + esc(p.unidade) + '</small></td>' +
          '<td class="num col-cons">' + (p.mediaDiaria ? p.mediaDiaria.toFixed(2).replace('.', ',') : '0') + '</td>' +
          '<td class="num">' + p.leadTime + ' d</td>' +
          '<td class="num col-ponto">' + int(p.ponto) + '</td>' +
          '<td class="num"><b>' + (p.comprar ? int(p.comprar) : '—') + '</b></td>' +
          '<td class="num">' + (p.custoCompra ? fmt(p.custoCompra) : '—') + '</td>' +
          '<td class="num col-date">' + pedir + '</td>' +
          '<td class="num col-date">' + (p.entregaEm ? brDataCurta(p.entregaEm) : '—') + '</td>' +
          '<td>' + compraPill(p.urgencia) + '</td>' +
          '<td class="actions">' + (p.comprar ? '<button class="btn btn-outline btn-xs" data-buy="' + p.id + '" type="button">Comprar</button>' : '') + '</td>' +
        '</tr>';
      }).join('') + '</tbody></table>';
  }

  function renderDashboard() {
    const k = A.kpis(state.db, 30);
    const kpis = $('#kpis');
    if (!kpis) return;

    if (!state.db.produtos.length) {
      kpis.innerHTML = '';
      $('#chFluxo').innerHTML = vazio('Nenhum produto cadastrado', 'Cadastre um produto ou importe sua planilha para começar.');
      if ($('#chDonut')) $('#chDonut').innerHTML = '';
      if ($('#donutLegend')) $('#donutLegend').innerHTML = '';
      $('#chCategoria').innerHTML = vazio('Sem dados', 'A receita por categoria aparece após as primeiras saídas.');
      $('#chCapital').innerHTML = vazio('Sem dados', 'O capital em estoque aparece após o cadastro.');
      $('#miniAlertas').innerHTML = '<div class="empty"><strong>Comece agora</strong>Use <b>Importar Excel</b> para trazer seu catálogo em segundos.</div>';
      return;
    }

    const cobertura = k.saidas > 0 ? Math.round(k.unidades / (k.saidas / 30)) : null;
    const plano = E.planoCompras(state.db, 30);
    const compras = plano.filter((p) => p.comprar > 0);
    const rupturas = compras.filter((p) => p.urgencia === 'ruptura').length;
    kpis.innerHTML = [
      kpiCard('Capital em estoque', fmt2(k.valorCusto), int(k.unidades) + ' un. em ' + int(k.produtos) + (k.produtos === 1 ? ' produto' : ' produtos'), '<span class="kpi-ico green">Σ</span>'),
      kpiCard('Compras necessárias', int(compras.length), compras.length ? int(rupturas) + ' em ruptura · ' + int(compras.length - rupturas) + ' abaixo do ponto' : 'tudo acima do ponto de pedido', '<span class="kpi-ico ' + (compras.length ? 'amber' : 'green') + '">!</span>'),
      kpiCard('Saídas (30 dias)', int(k.saidas) + ' un.', 'Entradas: ' + int(k.entradas) + ' un.', '<span class="kpi-ico blue">↓</span>'),
      kpiCard('Cobertura estimada', cobertura == null ? '—' : cobertura + ' dias', 'Receita 90d: ' + fmt(k.receita90), '<span class="kpi-ico violet">≈</span>'),
    ].join('');

    desenharFluxo();

    const cat = E.catalogo(state.db);
    const status = { ok: 0, baixo: 0, zerado: 0 };
    cat.forEach((p) => status[p.status]++);
    C.donut($('#chDonut'), $('#donutLegend'), {
      items: [
        { label: 'Em ordem', value: status.ok, color: C.COLORS.brand },
        { label: 'Estoque baixo', value: status.baixo, color: C.COLORS.amber },
        { label: 'Zerado', value: status.zerado, color: C.COLORS.red },
      ],
      center: 'produtos',
      empty: 'Sem produtos',
    });

    const receita90 = A.receitaCategoria(state.db, 90);
    const receita = receita90.slice(0, 7);
    C.bars($('#chCategoria'), {
      items: receita.map((x) => ({ label: x.label, value: x.value, extra: int(x.unidades) + ' un.' })),
      format: 'money',
      empty: 'Nenhuma saída registrada nos últimos 90 dias',
    });
    const totalReceita = receita90.reduce((a, x) => a + x.value, 0);
    chartFoot($('#chCategoria'), '<span>Receita total (90 dias)</span><b>' + fmt2(totalReceita) + '</b>');

    const capital = cat.slice().sort((a, b) => b.valorCusto - a.valorCusto).filter((p) => p.valorCusto > 0).slice(0, 8);
    C.bars($('#chCapital'), {
      items: capital.map((p) => ({ label: p.nome, value: p.valorCusto, extra: int(p.saldo) + ' ' + p.unidade })),
      format: 'money',
      empty: 'Nenhum produto com saldo em estoque',
    });
    chartFoot($('#chCapital'), '<span>Capital total em estoque</span><b>' + fmt2(k.valorCusto) + '</b>');

    const alertas = compras.slice(0, 6);
    $('#miniAlertas').innerHTML = alertas.length ? tabelaAlertas(alertas, false) :
      '<div class="empty ok"><svg viewBox="0 0 24 24"><path d="M20 6 9 17l-5-5"/></svg><strong>Tudo em ordem</strong>Nenhum produto precisa de compra agora.</div>';
  }

  function chartFoot(host, html) {
    if (!host) return;
    const card = host.closest('.card');
    if (!card) return;
    const antigo = card.querySelector('.chart-foot');
    if (antigo) antigo.remove();
    const div = document.createElement('div');
    div.className = 'chart-foot';
    div.innerHTML = html;
    host.after(div);
  }

  function desenharFluxo() {
    const f = A.fluxoDiario(state.db, state.dias);
    C.columns($('#chFluxo'), {
      labels: f.labels,
      series: [
        { name: 'Entradas', values: f.entradas, color: C.COLORS.brand },
        { name: 'Saídas', values: f.saidas, color: C.COLORS.blue },
      ],
      height: 300,
      rotate: state.dias > 30,
      line: 1,
      empty: 'Nenhuma movimentação no período',
    });
    const totE = f.entradas.reduce((a, b) => a + b, 0);
    const totS = f.saidas.reduce((a, b) => a + b, 0);
    chartFoot($('#chFluxo'), '<span>Entradas no período</span><b>' + int(totE) + ' un.</b><span>Saídas</span><b>' + int(totS) + ' un.</b>');
  }

  function vazio(titulo, texto) {
    return '<div class="empty"><strong>' + esc(titulo) + '</strong>' + esc(texto) + '</div>';
  }

  function tabelaAlertas(lista, completo) {
    const linhas = lista.map((p) => {
      const sugestao = p.comprar != null ? p.comprar : Math.max(p.minimo * 2 - p.saldo, p.minimo - p.saldo, 1);
      const cobertura = p.status === 'zerado' ? '<span class="pill red">Zerado</span>' : '<span class="pill amber">Baixo</span>';
      return '<tr data-row="' + p.id + '">' +
        '<td><span class="prod-name"><b>' + esc(p.nome) + '</b><small class="sku">' + esc(p.sku) + '</small></span></td>' +
        '<td class="muted">' + esc(p.fornecedor || '—') + '</td>' +
        '<td class="num strong">' + int(p.saldo) + '</td>' +
        '<td class="num muted">' + int(p.minimo) + '</td>' +
        '<td class="num">' + int(Math.ceil(sugestao)) + ' ' + esc(p.unidade) + '</td>' +
        (completo ? '<td class="num">' + fmt(Math.ceil(sugestao) * p.custo) + '</td><td>' + cobertura + '</td>' : '') +
        '<td class="actions"><button class="btn btn-outline btn-xs" data-buy="' + p.id + '" type="button">Repor</button></td>' +
      '</tr>';
    }).join('');
    return '<table class="tbl"><thead><tr><th>Produto</th><th>Fornecedor</th><th class="num">Saldo</th><th class="num">Mínimo</th><th class="num">Sugestão</th>' +
      (completo ? '<th class="num">Custo estimado</th><th>Situação</th>' : '') +
      '<th class="actions"></th></tr></thead><tbody>' + linhas + '</tbody></table>';
  }

  /* ================= produtos ================= */
  function produtosFiltrados() {
    const q = E.normalizeHeader(state.busca);
    const cat = E.catalogo(state.db);
    let lista = cat.filter((p) => {
      if (state.fCategoria && p.categoria !== state.fCategoria) return false;
      if (state.fStatus && p.status !== state.fStatus) return false;
      if (!q) return true;
      return E.normalizeHeader(p.nome).includes(q) || E.normalizeHeader(p.sku).includes(q) ||
        E.normalizeHeader(p.categoria).includes(q) || E.normalizeHeader(p.fornecedor).includes(q);
    });
    const { chave, dir } = state.ordem;
    const val = (p) => {
      if (chave === 'nome' || chave === 'categoria' || chave === 'fornecedor') return E.normalizeHeader(p[chave]);
      if (chave === 'status') return ({ zerado: 0, baixo: 1, ok: 2 })[p.status];
      return Number(p[chave]) || 0;
    };
    lista.sort((a, b) => {
      const va = val(a), vb = val(b);
      if (va === vb) return E.normalizeHeader(a.nome).localeCompare(E.normalizeHeader(b.nome));
      return (va > vb ? 1 : -1) * dir;
    });
    return lista;
  }

  function th(chave, rotulo, classe) {
    const ativo = state.ordem.chave === chave;
    const seta = ativo ? (state.ordem.dir === 1 ? ' ↑' : ' ↓') : '';
    return '<th class="' + (classe || '') + ' sortable' + (ativo ? ' sorted' : '') + '" data-sort="' + chave + '" title="Ordenar por ' + esc(rotulo) + '">' + esc(rotulo) + seta + '</th>';
  }

  function renderProdutos() {
    const box = $('#tabelaProdutos');
    if (!box) return;
    const lista = produtosFiltrados();
    const cats = [...new Set(state.db.produtos.map((p) => p.categoria))].sort((a, b) => a.localeCompare(b));
    const sel = $('#fCategoria');
    if (sel) {
      const atual = state.fCategoria;
      sel.innerHTML = '<option value="">Todas as categorias</option>' + cats.map((c) => '<option value="' + esc(c) + '"' + (c === atual ? ' selected' : '') + '>' + esc(c) + '</option>').join('');
      sel.value = atual;
    }

    if (!lista.length) { box.innerHTML = vazio('Nenhum produto encontrado', state.db.produtos.length ? 'Ajuste os filtros ou limpe a busca.' : 'Cadastre o primeiro produto para começar.'); return; }

    const total = lista.reduce((a, p) => a + p.valorCusto, 0);
    const un = lista.reduce((a, p) => a + p.saldo, 0);

    box.innerHTML = '<table class="tbl tbl-prod"><thead><tr>' +
      th('nome', 'Produto') + th('categoria', 'Categoria', 'col-cat') +
      th('saldo', 'Saldo', 'num') + th('minimo', 'Mínimo', 'num col-min') +
      th('custo', 'Custo', 'num') + th('preco', 'Venda', 'num col-preco') +
      th('valorCusto', 'Valor custo', 'num') + th('status', 'Status') + th('ultimaMov', 'Última mov.', 'col-cat') +
      '<th class="actions"></th></tr></thead><tbody>' +
      lista.map((p) => {
        const st = p.status === 'zerado' ? '<span class="pill red">Zerado</span>' : p.status === 'baixo' ? '<span class="pill amber">Baixo</span>' : '<span class="pill green">OK</span>';
        return '<tr data-row="' + p.id + '">' +
          '<td><div class="prod-cell">' + (p.img
            ? '<span class="prod-thumb"><img src="' + p.img + '" alt="" loading="lazy" decoding="async"></span>'
            : '<span class="prod-thumb ph" aria-hidden="true">' + esc(iniciais(p.nome)) + '</span>') +
            '<span class="prod-name"><b>' + esc(p.nome) + '</b><small class="sku">' + esc(p.sku || 'sem SKU') + (p.local ? ' · ' + esc(p.local) : '') + '</small></span></div></td>' +
          '<td class="col-cat">' + esc(p.categoria) + '</td>' +
          '<td class="num strong">' + int(p.saldo) + ' <small class="unit">' + esc(p.unidade) + '</small></td>' +
          '<td class="num col-min">' + int(p.minimo) + '</td>' +
          '<td class="num">' + fmt(p.custo) + '</td>' +
          '<td class="num col-preco">' + fmt(p.preco) + '</td>' +
          '<td class="num">' + fmt(p.valorCusto) + '</td>' +
          '<td>' + st + '</td>' +
          '<td class="col-cat muted">' + (p.ultimaMov ? brData(p.ultimaMov) : '—') + '</td>' +
          '<td class="actions"><button class="mini-act" data-mov="' + p.id + '" title="Movimentar" aria-label="Movimentar ' + esc(p.nome) + '"><svg viewBox="0 0 24 24"><path d="M7 4v16m0 0-3-3m3 3 3-3M17 20V4m0 0-3 3m3-3 3 3"/></svg></button>' +
          '<button class="mini-act" data-edit="' + p.id + '" title="Editar" aria-label="Editar ' + esc(p.nome) + '"><svg viewBox="0 0 24 24"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg></button></td>' +
          '</tr>';
      }).join('') + '</tbody></table>' +
      '<div class="tbl-foot"><span>' + plural(lista.length, 'produto', 'produtos') + ' · ' + int(un) + ' un. · ' + fmt2(total) + ' a custo</span>' +
      '<button class="btn btn-outline btn-xs" id="btnCsv" type="button">Exportar CSV</button></div>';
  }

  function brData(iso) {
    if (!iso) return '—';
    const [a, m, d] = iso.split('-');
    return d + '/' + m + '/' + a;
  }

  /* ================= movimentações ================= */
  function movsFiltradas() {
    const q = E.normalizeHeader(state.busca);
    const porId = new Map(state.db.produtos.map((p) => [p.id, p]));
    return state.db.movimentacoes.filter((m) => {
      if (state.mTipo && m.tipo !== state.mTipo) return false;
      if (state.mDe && m.data < state.mDe) return false;
      if (state.mAte && m.data > state.mAte) return false;
      if (!q) return true;
      const p = porId.get(m.produtoId) || {};
      return E.normalizeHeader(p.nome).includes(q) || E.normalizeHeader(p.sku).includes(q) || E.normalizeHeader(m.motivo).includes(q) || E.normalizeHeader(m.doc).includes(q);
    }).sort((a, b) => (b.data || '').localeCompare(a.data || '') || (b.criadoEm || '').localeCompare(a.criadoEm || ''));
  }

  function renderMovs() {
    const box = $('#tabelaMov');
    if (!box) return;
    const lista = movsFiltradas();
    const porId = new Map(state.db.produtos.map((p) => [p.id, p]));
    const entradas = lista.filter((m) => m.tipo === 'entrada').reduce((a, m) => a + m.qtd, 0);
    const saidas = lista.filter((m) => m.tipo === 'saida').reduce((a, m) => a + m.qtd, 0);

    if (!lista.length) {
      box.innerHTML = vazio('Nenhuma movimentação', 'Registre uma entrada, saída ou ajuste para ver o histórico.');
      return;
    }
    const visiveis = lista.slice(0, state.limiteMovs);
    box.innerHTML = '<div class="mov-resumo"><span class="chip green">+' + int(entradas) + ' un. entradas</span><span class="chip blue">−' + int(saidas) + ' un. saídas</span><span class="chip">' + lista.length + ' registro(s)</span></div>' +
      '<table class="tbl"><thead><tr><th>Data</th><th>Produto</th><th>Tipo</th><th class="num">Qtd.</th><th class="num">Custo total</th><th class="col-cat">Motivo</th><th class="col-cat">Doc.</th><th class="actions"></th></tr></thead><tbody>' +
      visiveis.map((m) => {
        const p = porId.get(m.produtoId) || { nome: '(produto removido)', unidade: '', sku: '' };
        const tipo = m.tipo === 'entrada' ? '<span class="pill green">Entrada</span>' : m.tipo === 'saida' ? '<span class="pill blue">Saída</span>' : '<span class="pill amber">Ajuste</span>';
        const sinal = m.tipo === 'entrada' ? '+' : m.tipo === 'saida' ? '−' : m.qtd >= 0 ? '+' : '−';
        const qtd = sinal + int(Math.abs(m.qtd));
        return '<tr><td class="nowrap">' + brData(m.data) + '</td>' +
          '<td><span class="prod-name"><b>' + esc(p.nome) + '</b><small class="sku">' + esc(p.sku || '') + '</small></span></td>' +
          '<td>' + tipo + '</td>' +
          '<td class="num strong">' + qtd + '</td>' +
          '<td class="num">' + fmt(m.qtd * (m.custo || p.custo || 0)) + '</td>' +
          '<td class="col-cat muted">' + esc(m.motivo || '—') + '</td>' +
          '<td class="col-cat muted">' + esc(m.doc || '—') + '</td>' +
          '<td class="actions"><button class="mini-act danger" data-delmov="' + m.id + '" title="Excluir movimentação" aria-label="Excluir movimentação"><svg viewBox="0 0 24 24"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></svg></button></td></tr>';
      }).join('') + '</tbody></table>' +
      (lista.length > visiveis.length ? '<div class="tbl-foot"><button class="btn btn-outline btn-sm" id="btnMaisMovs" type="button">Mostrar mais (' + (lista.length - visiveis.length) + ')</button></div>' : '');
  }

  /* ================= relatórios ================= */
  function renderRelatorios() {
    const cat = E.catalogo(state.db);
    const abc = A.curvaABC(cat);
    const total = abc.total || 1;
    const cores = { A: C.COLORS.brand, B: C.COLORS.blue, C: '#a8b6b1' };
    const soma = (g) => abc.classes[g].valor;

    if ($('#abcBox')) {
      if (!cat.length) $('#abcBox').innerHTML = vazio('Sem dados', 'Cadastre produtos para ver a curva ABC.');
      else $('#abcBox').innerHTML = '<div class="abc-bar">' + ['A', 'B', 'C'].map((g) => {
        const w = (soma(g) / total) * 100;
        return w > 0.4 ? '<div class="abc-seg" style="width:' + w + '%;background:' + cores[g] + '" title="Classe ' + g + ': ' + fmt2(soma(g)) + '">' + (w > 9 ? g : '') + '</div>' : '';
      }).join('') + '</div>' +
      '<div class="abc-rows">' + ['A', 'B', 'C'].map((g) => '<div class="abc-row" style="border-left:3px solid ' + cores[g] + '"><b>' + fmt2(soma(g)) + '</b><span>Classe ' + g + ' · ' + abc.classes[g].itens.length + ' produto(s) · ' + Math.round((soma(g) / total) * 100) + '% do capital</span></div>').join('') + '</div>';
    }

    const prev = A.previsao(state.db, 30).filter((p) => p.diasRestantes != null && p.diasRestantes <= 45);
    if ($('#tabelaAlertas')) {
      if (!prev.length) $('#tabelaAlertas').innerHTML = '<div class="empty ok"><svg viewBox="0 0 24 24"><path d="M20 6 9 17l-5-5"/></svg><strong>Sem risco de ruptura</strong>Nenhum produto deve zerar nos próximos 45 dias.</div>';
      else $('#tabelaAlertas').innerHTML = '<table class="tbl"><thead><tr><th>Produto</th><th class="num">Saldo</th><th class="num">Consumo/dia</th><th class="num">Cobertura</th><th>Ruptura prevista</th><th class="actions"></th></tr></thead><tbody>' +
        prev.slice(0, 20).map((p) => '<tr><td><span class="prod-name"><b>' + esc(p.nome) + '</b><small class="sku">' + esc(p.sku) + '</small></span></td>' +
          '<td class="num strong">' + int(p.saldo) + ' ' + esc(p.unidade) + '</td>' +
          '<td class="num">' + (p.mediaDiaria ? p.mediaDiaria.toFixed(2).replace('.', ',') : '—') + '</td>' +
          '<td class="num">' + (p.diasRestantes <= 7 ? '<span class="pill red">' + p.diasRestantes + ' dias</span>' : '<span class="pill amber">' + p.diasRestantes + ' dias</span>') + '</td>' +
          '<td class="muted">' + brData(p.rupturaEm) + '</td>' +
          '<td class="actions"><button class="btn btn-outline btn-xs" data-mov="' + p.id + '" data-mov-tipo="entrada" type="button">Repor</button></td></tr>').join('') + '</tbody></table>';
    }
  }

  /* ================= formulários ================= */
  function campo(nome, rotulo, valor, opts) {
    const o = opts || {};
    const cls = o.full ? 'field full' : 'field';
    const attrs = [
      'name="' + nome + '"',
      o.type ? 'type="' + o.type + '"' : '',
      'value="' + esc(valor == null ? '' : valor) + '"',
      o.placeholder ? 'placeholder="' + esc(o.placeholder) + '"' : '',
      o.inputmode ? 'inputmode="' + o.inputmode + '"' : '',
      o.maxlength ? 'maxlength="' + o.maxlength + '"' : '',
      o.list ? 'list="' + o.list + '"' : '',
      o.autofocus ? 'autofocus' : '',
    ].filter(Boolean).join(' ');
    return '<div class="' + cls + '"><label>' + rotulo + (o.hint ? ' <small>' + o.hint + '</small>' : '') + '</label>' +
      '<input ' + attrs + '>' + (o.err ? '<span class="err"></span>' : '') + '</div>';
  }

  function formProduto(p) {
    const prod = p || { sku: '', nome: '', categoria: 'Geral', unidade: 'UN', custo: 0, preco: 0, minimo: 0, leadTime: 7, seguranca: 0, fornecedor: '', local: '', obs: '', img: '' };
    const cats = [...new Set(state.db.produtos.map((x) => x.categoria))].sort((a, b) => a.localeCompare(b));
    const previa = prod.img ? '<img src="' + prod.img + '" alt="Prévia da foto do produto">' : '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="3" width="18" height="18" rx="3"/><circle cx="9" cy="9" r="2"/><path d="m21 15-4.5-4.5L6 21"/></svg>';
    return '<div class="form-grid">' +
      '<div class="field full"><label>Foto do produto <small>(opcional)</small></label>' +
        '<div class="img-pick" data-img-pick>' +
          '<div class="img-prev' + (prod.img ? ' has' : '') + '" data-img-prev>' + previa + '</div>' +
          '<div class="img-pick-copy"><div class="img-pick-btns">' +
            '<button class="btn btn-outline btn-sm" type="button" data-img-choose>Escolher imagem</button>' +
            '<button class="btn btn-ghost btn-sm" type="button" data-img-clear' + (prod.img ? '' : ' hidden') + '>Remover</button>' +
          '</div><p>Arraste, cole (Ctrl+V) ou escolha um arquivo JPG, PNG ou WebP até 8 MB. A foto é recortada em quadrado, otimizada e embutida na planilha Excel.</p></div>' +
          '<input type="file" accept="image/jpeg,image/png,image/webp" data-img-file hidden>' +
        '</div></div>' +
      campo('sku', 'SKU / Código', prod.sku, { maxlength: 40, placeholder: 'Ex.: ELT-001', err: true }) +
      campo('unidade', 'Unidade', prod.unidade, { maxlength: 6, list: 'unidList', placeholder: 'UN' }) +
      campo('nome', 'Nome do produto *', prod.nome, { maxlength: 120, placeholder: 'Ex.: Fone Bluetooth Pro', err: true, full: true }) +
      campo('categoria', 'Categoria', prod.categoria, { maxlength: 40, list: 'catList' }) +
      campo('fornecedor', 'Fornecedor', prod.fornecedor, { maxlength: 60 }) +
      campo('custo', 'Preço de custo (R$)', prod.custo || '', { inputmode: 'decimal', placeholder: '0,00' }) +
      campo('preco', 'Preço de venda (R$)', prod.preco || '', { inputmode: 'decimal', placeholder: '0,00' }) +
      campo('minimo', 'Estoque mínimo', prod.minimo || '', { inputmode: 'decimal', placeholder: '0', hint: '(alerta)' }) +
      campo('leadTime', 'Prazo de entrega (dias)', prod.leadTime == null ? 7 : prod.leadTime, { inputmode: 'numeric', placeholder: '7', hint: '(fornecedor)' }) +
      campo('seguranca', 'Estoque de segurança', prod.seguranca || '', { inputmode: 'decimal', placeholder: '0', hint: '(un.)' }) +
      (p ? '' : campo('estoqueInicial', 'Estoque inicial', '', { inputmode: 'decimal', placeholder: '0', hint: '(gera entrada)' })) +
      campo('local', 'Localização', prod.local, { maxlength: 40, placeholder: 'Ex.: Prateleira A3' }) +
      '<div class="field full"><label>Observações</label><textarea name="obs" rows="2" maxlength="500">' + esc(prod.obs || '') + '</textarea></div>' +
      '<datalist id="unidList"><option>UN</option><option>CX</option><option>KG</option><option>L</option><option>M</option><option>PCT</option><option>RES</option></datalist>' +
      '<datalist id="catList">' + cats.map((c) => '<option value="' + esc(c) + '">').join('') + '</datalist>' +
      '</div>';
  }

  function lerForm(caixa) {
    const obj = {};
    $$('input, select, textarea', caixa).forEach((n) => { if (n.name) obj[n.name] = n.value.trim(); });
    return obj;
  }

  function marcarInvalido(caixa, nome, msg) {
    const input = caixa.querySelector('[name="' + nome + '"]');
    const field = input && input.closest('.field');
    if (!field) return;
    field.classList.add('invalid');
    const err = field.querySelector('.err');
    if (err) err.textContent = msg || 'Campo obrigatório';
    input.focus();
  }

  function limparInvalidos(caixa) {
    $$('.field', caixa).forEach((f) => { f.classList.remove('invalid'); const e = f.querySelector('.err'); if (e) e.textContent = ''; });
  }

  function abrirProduto(id) {
    const atual = id ? state.db.produtos.find((p) => p.id === id) : null;
    if (id && !atual) { toast('Produto não encontrado', 'Ele pode ter sido excluído.', 'err'); return; }
    const m = modal(atual ? 'Editar produto' : 'Novo produto', atual ? atual.sku : 'Preencha os dados do item', formProduto(atual),
      '<button class="btn btn-outline" data-close type="button">Cancelar</button>' +
      '<button class="btn btn-primary" data-save type="button">' + (atual ? 'Salvar alterações' : 'Cadastrar produto') + '</button>');
    const fotoAtual = ligarImagem(m.el, atual && atual.img);

    m.el.querySelector('[data-save]').onclick = () => {
      const v = lerForm(m.el);
      limparInvalidos(m.el);
      if (!v.nome) { marcarInvalido(m.el, 'nome', 'Informe o nome do produto'); return; }
      const sku = v.sku || (v.nome.toUpperCase().replace(/[^A-Z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 20) || 'SKU');
      const repetido = state.db.produtos.some((p) => p.id !== (atual && atual.id) && p.sku && E.normalizeHeader(p.sku) === E.normalizeHeader(sku));
      if (repetido) { marcarInvalido(m.el, 'sku', 'Já existe um produto com este SKU'); return; }

      const dados = {
        sku, nome: v.nome,
        categoria: v.categoria || 'Geral',
        unidade: (v.unidade || 'UN').toUpperCase(),
        custo: E.round2(E.num(v.custo)),
        preco: E.round2(E.num(v.preco)),
        minimo: E.round3(E.num(v.minimo)),
        leadTime: Math.min(365, Math.max(0, Math.round(E.num(v.leadTime)))),
        seguranca: Math.max(0, E.round3(E.num(v.seguranca))),
        fornecedor: v.fornecedor || '',
        local: v.local || '',
        obs: v.obs || '',
        img: fotoAtual(),
      };
      if (atual) {
        Object.assign(atual, dados);
        commit();
        render();
        m.close();
        toast('Produto atualizado', dados.nome);
        if (state.drawer === atual.id) abrirDrawer(atual.id);
        return;
      }
      const novo = Object.assign({ id: E.uid('p'), ativo: true, criadoEm: E.today(), codBarras: '' }, dados);
      state.db.produtos.push(novo);
      const inicial = E.round3(E.num(v.estoqueInicial));
      if (inicial > 0) {
        state.db.movimentacoes.push({
          id: E.uid('m'), data: E.today(), tipo: E.MOV.ENTRADA, produtoId: novo.id,
          qtd: inicial, custo: novo.custo, preco: 0, motivo: 'Saldo inicial',
          doc: '', obs: '', criadoEm: E.nowStamp(), origem: 'manual',
        });
      }
      commit({ immediate: true });
      m.close();
      if (state.view !== 'produtos') go('produtos'); else render();
      toast('Produto cadastrado', inicial > 0 ? 'Com saldo inicial de ' + int(inicial) + ' ' + novo.unidade : novo.nome);
    };
  }

  function opcoesProdutos(selecionado) {
    const cat = E.catalogo(state.db).sort((a, b) => a.nome.localeCompare(b.nome));
    return cat.map((p) => '<option value="' + p.id + '"' + (p.id === selecionado ? ' selected' : '') + '>' + esc(p.nome) + ' — ' + int(p.saldo) + ' ' + esc(p.unidade) + '</option>').join('');
  }

  function abrirMov(produtoId, tipoInicial, prefill) {
    if (!state.db.produtos.length) { toast('Cadastre um produto primeiro', 'Sem produtos não é possível movimentar estoque.', 'warn'); return; }
    const tipo = tipoInicial || 'entrada';
    const corpo = '<div class="form-grid">' +
      '<div class="field"><label>Tipo</label><select name="tipo">' +
        ['entrada', 'saida', 'ajuste'].map((t) => '<option value="' + t + '"' + (t === tipo ? ' selected' : '') + '>' + E.MOV_LABEL[t] + '</option>').join('') +
      '</select></div>' +
      campo('data', 'Data', E.today(), { type: 'date' }) +
      '<div class="field full"><label>Produto *</label><select name="produto">' + opcoesProdutos(produtoId) + '</select></div>' +
      campo('qtd', 'Quantidade *', '', { inputmode: 'decimal', placeholder: '0', err: true, autofocus: true }) +
      campo('custo', 'Custo unitário (R$)', '', { inputmode: 'decimal', placeholder: '0,00', hint: '(entrada)' }) +
      campo('preco', 'Preço de venda (R$)', '', { inputmode: 'decimal', placeholder: '0,00', hint: '(opcional)' }) +
      campo('motivo', 'Motivo', '', { maxlength: 120, list: 'motivosList' }) +
      campo('doc', 'Documento / NF', '', { maxlength: 40, placeholder: 'NF-1234' }) +
      '<div class="field full"><label>Observações</label><input name="obs" maxlength="500"></div>' +
      '<datalist id="motivosList"><option>Compra</option><option>Venda</option><option>Devolução</option><option>Perda</option><option>Inventário</option><option>Transferência</option></datalist>' +
      '<div class="field full"><div class="mov-hint" id="movHint"></div></div>' +
      '</div>';

    const m = modal('Nova movimentação', 'Atualize o saldo do produto', corpo,
      '<button class="btn btn-outline" data-close type="button">Cancelar</button>' +
      '<button class="btn btn-primary" data-save type="button">Registrar</button>');

    const sel = m.el.querySelector('[name=produto]');
    const selTipo = m.el.querySelector('[name=tipo]');
    const qtd = m.el.querySelector('[name=qtd]');
    const custo = m.el.querySelector('[name=custo]');
    const preco = m.el.querySelector('[name=preco]');
    const motivo = m.el.querySelector('[name=motivo]');
    const hint = m.el.querySelector('#movHint');
    if (prefill) {
      if (prefill.qtd != null) qtd.value = String(prefill.qtd);
      if (prefill.custo != null) custo.value = Number(prefill.custo).toFixed(2).replace('.', ',');
      if (prefill.motivo) motivo.value = prefill.motivo;
    }

    const produtoAtual = () => E.catalogo(state.db).find((p) => p.id === sel.value);
    const atualizarHint = () => {
      const p = produtoAtual();
      if (!p) { hint.textContent = ''; return; }
      const q = E.num(qtd.value);
      const delta = selTipo.value === 'entrada' ? q : selTipo.value === 'saida' ? -q : q;
      const depois = E.round3(p.saldo + delta);
      hint.className = 'mov-hint' + (depois < 0 ? ' danger' : '');
      hint.innerHTML = 'Saldo atual: <b>' + int(p.saldo) + ' ' + esc(p.unidade) + '</b> · depois deste lançamento: <b>' + int(depois) + '</b>' +
        (depois < 0 ? ' <span class="pill red">saldo negativo</span>' : '');
      if (selTipo.value !== 'entrada' && p.preco > 0 && !preco.value) preco.placeholder = p.preco.toFixed(2).replace('.', ',');
      if (selTipo.value === 'entrada' && p.custo > 0 && !custo.value) custo.placeholder = p.custo.toFixed(2).replace('.', ',');
    };
    const trocarTipo = () => {
      const t = selTipo.value;
      m.el.querySelector('[name=qtd]').closest('.field').querySelector('label').textContent = t === 'ajuste' ? 'Quantidade do ajuste (+/−) *' : 'Quantidade *';
      motivo.value = motivo.value || (t === 'entrada' ? 'Compra' : t === 'saida' ? 'Venda' : 'Inventário');
      atualizarHint();
    };
    selTipo.onchange = trocarTipo;
    sel.onchange = atualizarHint;
    [qtd, custo].forEach((n) => n.addEventListener('input', atualizarHint));
    setTimeout(trocarTipo, 30);

    m.el.querySelector('[data-save]').onclick = () => {
      const v = lerForm(m.el);
      limparInvalidos(m.el);
      const p = produtoAtual();
      if (!p) { toast('Selecione um produto', '', 'err'); return; }
      const q = E.round3(E.num(v.qtd));
      if (!q) { marcarInvalido(m.el, 'qtd', 'Informe uma quantidade diferente de zero'); return; }
      if (v.tipo !== 'ajuste' && q < 0) { marcarInvalido(m.el, 'qtd', 'Use o tipo Ajuste para quantidades negativas'); return; }
      const data = E.parseDate(v.data) || E.today();
      const custoUnit = E.round2(E.num(v.custo));
      const precoUnit = E.round2(E.num(v.preco));
      const saldoAntes = p.saldo;
      const delta = v.tipo === 'entrada' ? q : v.tipo === 'saida' ? -q : q;
      const saldoDepois = E.round3(saldoAntes + delta);

      const registrar = () => {
        state.db.movimentacoes.push({
          id: E.uid('m'), data, tipo: v.tipo, produtoId: p.id, qtd: q,
          custo: custoUnit, preco: precoUnit,
          motivo: v.motivo || E.MOV_LABEL[v.tipo], doc: v.doc || '', obs: v.obs || '',
          criadoEm: E.nowStamp(), origem: 'manual',
        });
        if (v.tipo === 'entrada' && custoUnit > 0) {
          const base = state.db.produtos.find((x) => x.id === p.id);
          if (base) {
            const total = Math.max(saldoAntes, 0) + q;
            base.custo = total > 0 ? E.round2(((Math.max(saldoAntes, 0) * base.custo) + (q * custoUnit)) / total) : custoUnit;
          }
        }
        commit({ immediate: true });
        render();
        m.close();
        toast('Movimentação registrada', E.MOV_LABEL[v.tipo] + ' de ' + int(Math.abs(q)) + ' ' + p.unidade + ' · ' + p.nome);
        if (state.drawer === p.id) abrirDrawer(p.id);
      };

      if (saldoDepois < 0) {
        confirmar('Saldo ficaria negativo', 'O saldo de <b>' + esc(p.nome) + '</b> passaria para <b>' + int(saldoDepois) + ' ' + esc(p.unidade) + '</b>. Deseja continuar?', 'Continuar', true)
          .then((ok) => { if (ok) registrar(); });
        return;
      }
      registrar();
    };
  }

  /* ================= ficha do produto ================= */
  function abrirDrawer(id) {
    const p = E.catalogo(state.db).find((x) => x.id === id);
    if (!p) { fecharDrawer(); return; }
    state.drawer = id;
    const drawer = $('#drawer');
    const scrim = $('#drawerScrim');
    if (!drawer) return;
    const movs = state.db.movimentacoes.filter((m) => m.produtoId === id).sort((a, b) => (b.data || '').localeCompare(a.data || '') || (b.criadoEm || '').localeCompare(a.criadoEm || ''));
    const prev = A.previsao(state.db, 30).find((x) => x.id === id);
    const plano = E.planoCompras(state.db, 30).find((x) => x.id === id) || {};
    const st = p.status === 'zerado' ? '<span class="pill red">Zerado</span>' : p.status === 'baixo' ? '<span class="pill amber">Estoque baixo</span>' : '<span class="pill green">Em ordem</span>';

    drawer.innerHTML = '<div class="dr-h"><div><h2>' + esc(p.nome) + '</h2><p>' + esc(p.sku || 'sem SKU') + ' · ' + esc(p.categoria) + ' ' + st + '</p></div>' +
      '<div class="dr-head-acts"><button class="icon-btn danger" data-dr-del type="button" aria-label="Excluir produto" title="Excluir produto"><svg viewBox="0 0 24 24"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></svg></button>' +
      '<button class="icon-btn" data-dr-close type="button" aria-label="Fechar">✕</button></div></div>' +
      '<div class="dr-b">' +
      (p.img ? '<figure class="dr-photo"><img src="' + p.img + '" alt="Foto de ' + esc(p.nome) + '"></figure>' : '') +
      '<div class="dr-hero"><div><span>Saldo disponível</span><strong>' + int(p.saldo) + ' <small>' + esc(p.unidade) + '</small></strong></div>' +
      '<div class="dr-mini"><span>Mínimo: <b>' + int(p.minimo) + '</b></span><span>Custo médio: <b>' + fmt(p.custo) + '</b></span>' +
      '<span>Venda: <b>' + fmt(p.preco) + '</b></span></div></div>' +
      '<div class="dr-stats">' +
      '<div><span>Valor a custo</span><b>' + fmt2(p.valorCusto) + '</b></div>' +
      '<div><span>Valor a venda</span><b>' + fmt2(p.valorVenda) + '</b></div>' +
      '<div><span>Consumo/dia (30d)</span><b>' + (prev && prev.mediaDiaria ? prev.mediaDiaria.toFixed(2).replace('.', ',') : '0') + '</b></div>' +
      '<div><span>Cobertura</span><b>' + (prev && prev.diasRestantes != null ? prev.diasRestantes + ' dias' : '—') + '</b></div>' +
      '<div><span>Ponto de pedido</span><b>' + (plano.ponto != null ? int(plano.ponto) : '—') + '</b></div>' +
      '<div><span>Sugestão de compra</span><b>' + (plano.comprar ? int(plano.comprar) + ' ' + esc(p.unidade) : '—') + '</b></div>' +
      '</div>' +
      (plano.comprar ? '<div class="dr-buy"><div><span>Compra sugerida</span><b>' + int(plano.comprar) + ' ' + esc(p.unidade) + ' · ' + fmt(plano.custoCompra) + '</b>' +
        '<small>Pedir ' + (plano.pedirEm === E.today() ? 'hoje' : brData(plano.pedirEm)) + ' · entrega prevista ' + brData(plano.entregaEm) + '</small></div>' +
        '<button class="btn btn-primary btn-sm" data-dr-buy type="button">Registrar compra</button></div>' : '') +
      '<dl class="dr-info">' +
      '<div><dt>Fornecedor</dt><dd>' + esc(p.fornecedor || '—') + '</dd></div>' +
      '<div><dt>Localização</dt><dd>' + esc(p.local || '—') + '</dd></div>' +
      '<div><dt>Última movimentação</dt><dd>' + brData(p.ultimaMov) + '</dd></div>' +
      '<div><dt>Prazo de entrega</dt><dd>' + (p.leadTime != null ? p.leadTime + ' dias' : '—') + '</dd></div>' +
      '<div><dt>Estoque de segurança</dt><dd>' + int(p.seguranca || 0) + ' ' + esc(p.unidade) + '</dd></div>' +
      '<div><dt>Cadastrado em</dt><dd>' + brData(p.criadoEm) + '</dd></div>' +
      (p.obs ? '<div class="full"><dt>Observações</dt><dd>' + esc(p.obs) + '</dd></div>' : '') +
      '</dl>' +
      '<div class="dr-actions"><button class="btn btn-primary" data-dr-mov="entrada" type="button">+ Entrada</button>' +
      '<button class="btn btn-outline" data-dr-mov="saida" type="button">− Saída</button>' +
      '<button class="btn btn-outline" data-dr-mov="ajuste" type="button">Ajuste</button>' +
      '<button class="btn btn-ghost" data-dr-edit type="button">Editar</button></div>' +
      '<h3 class="dr-sub">Histórico <span>' + plural(movs.length, 'lançamento', 'lançamentos') + '</span></h3>' +
      (movs.length ? '<table class="tbl tbl-mini"><thead><tr><th>Data</th><th>Tipo</th><th class="num">Qtd.</th><th class="col-cat">Motivo</th></tr></thead><tbody>' +
        movs.slice(0, 25).map((m) => '<tr><td class="nowrap">' + brData(m.data) + '</td><td>' + E.MOV_LABEL[m.tipo] + '</td><td class="num ' + (m.tipo === 'saida' ? 'neg' : m.tipo === 'entrada' ? 'pos' : '') + '">' +
        (m.tipo === 'saida' ? '−' : m.tipo === 'entrada' ? '+' : m.qtd > 0 ? '+' : '−') + int(Math.abs(m.qtd)) + '</td><td class="col-cat muted">' + esc(m.motivo || '—') + '</td></tr>').join('') +
        '</tbody></table>' : '<p class="dr-empty">Nenhuma movimentação registrada.</p>') +
      '</div>';

    drawer.classList.add('open');
    document.body.classList.add('drawer-open');
    if (scrim) scrim.classList.add('open');
    drawer.setAttribute('aria-hidden', 'false');
    const foco = drawer.querySelector('[data-dr-close]');
    if (foco) foco.focus();

    drawer.onclick = (e) => {
      const t = e.target.closest('button');
      if (!t) return;
      if (t.hasAttribute('data-dr-close')) fecharDrawer();
      else if (t.hasAttribute('data-dr-edit')) abrirProduto(id);
      else if (t.dataset.drMov) abrirMov(id, t.dataset.drMov);
      else if (t.hasAttribute('data-dr-buy')) abrirMov(id, 'entrada', { qtd: plano.comprar, custo: p.custo, motivo: 'Compra' });
      else if (t.hasAttribute('data-dr-del')) excluirProduto(id);
    };
  }

  function fecharDrawer() {
    const drawer = $('#drawer'), scrim = $('#drawerScrim');
    state.drawer = null;
    if (drawer) { drawer.classList.remove('open'); drawer.setAttribute('aria-hidden', 'true'); }
    document.body.classList.remove('drawer-open');
    if (scrim) scrim.classList.remove('open');
  }

  /* ================= exclusões com desfazer ================= */
  function excluirProduto(id) {
    const p = state.db.produtos.find((x) => x.id === id);
    if (!p) { toast('Produto não encontrado', '', 'err'); return; }
    const movs = state.db.movimentacoes.filter((m) => m.produtoId === id);
    confirmar('Excluir produto?', 'O produto <b>' + esc(p.nome) + '</b> será removido' + (movs.length ? ' junto com ' + plural(movs.length, 'movimentação', 'movimentações') + ' do histórico' : '') + '.', 'Excluir', true)
      .then((ok) => {
        if (!ok) return;
        state.db.produtos = state.db.produtos.filter((x) => x.id !== id);
        state.db.movimentacoes = state.db.movimentacoes.filter((m) => m.produtoId !== id);
        fecharDrawer();
        commit({ immediate: true });
        render();
        toast('Produto excluído', p.nome, null, {
          label: 'Desfazer',
          onClick: () => {
            state.db.produtos.push(p);
            movs.forEach((m) => state.db.movimentacoes.push(m));
            commit({ immediate: true });
            render();
            toast('Exclusão desfeita', p.nome);
          },
        });
      });
  }

  function excluirMov(id) {
    const idx = state.db.movimentacoes.findIndex((m) => m.id === id);
    if (idx < 0) return;
    const mov = state.db.movimentacoes[idx];
    const p = state.db.produtos.find((x) => x.id === mov.produtoId);
    const nome = p ? p.nome : 'produto';
    confirmar('Excluir movimentação?', 'O lançamento de <b>' + int(Math.abs(mov.qtd)) + '</b> em <b>' + esc(nome) + '</b> será removido e o saldo recalculado.', 'Excluir', true)
      .then((ok) => {
        if (!ok) return;
        state.db.movimentacoes.splice(idx, 1);
        commit({ immediate: true });
        render();
        toast('Movimentação excluída', nome, null, {
          label: 'Desfazer',
          onClick: () => { state.db.movimentacoes.push(mov); commit({ immediate: true }); render(); },
        });
      });
  }

  /* ================= CSV ================= */
  function exportarCsv() {
    const lista = produtosFiltrados();
    if (!lista.length) { toast('Nada para exportar', 'Ajuste os filtros e tente novamente.', 'warn'); return; }
    const cab = ['SKU', 'Produto', 'Categoria', 'Unidade', 'Custo', 'Venda', 'Saldo', 'Minimo', 'Valor em estoque', 'Status', 'Fornecedor', 'Prazo (dias)', 'Seguranca'];
    const n = (v) => String(E.round2(v)).replace('.', ',');
    const linhas = lista.map((p) => [p.sku, p.nome, p.categoria, p.unidade, n(p.custo), n(p.preco), n(p.saldo), n(p.minimo), n(p.valorCusto), p.status, p.fornecedor, p.leadTime, n(p.seguranca)]
      .map((c) => '"' + String(c == null ? '' : c).replace(/"/g, '""') + '"').join(';'));
    const csv = '\uFEFF' + [cab.join(';')].concat(linhas).join('\r\n');
    window.ExcelExport.downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), 'Produtos_' + E.fileStamp() + '.csv');
    toast('CSV exportado', plural(lista.length, 'produto', 'produtos'));
  }

  /* ================= exportar Excel ================= */
  async function exportar() {
    const botoes = ['#btnExport', '#btnExportHero', '#btnComprasExcel'].map((s) => $(s)).filter(Boolean);
    botoes.forEach((b) => { b.disabled = true; b.dataset.txt = b.innerHTML; b.innerHTML = 'Gerando planilha...'; });
    try {
      await window.ExcelExport.downloadXlsx(state.db);
      const fotos = state.db.produtos.filter((p) => p.img).length;
      toast('Planilha gerada', '8 abas e 10 gráficos nativos do Excel' + (fotos ? (fotos === 1 ? ', com 1 foto embutida.' : ', com ' + fotos + ' fotos embutidas.') : '.'));
    } catch (e) {
      console.error(e);
      toast('Falha ao gerar a planilha', e && e.message ? e.message : 'Tente novamente.', 'err');
    } finally {
      botoes.forEach((b) => { b.disabled = false; b.innerHTML = b.dataset.txt || b.innerHTML; });
    }
  }

  /* ================= importação ================= */
  const CAMPOS_IMPORT = [
    ['', 'Ignorar'],
    ['sku', 'SKU / Código'],
    ['nome', 'Nome'],
    ['categoria', 'Categoria'],
    ['unidade', 'Unidade'],
    ['custo', 'Custo'],
    ['preco', 'Preço de venda'],
    ['estoque', 'Estoque'],
    ['minimo', 'Estoque mínimo'],
    ['leadTime', 'Prazo de entrega (dias)'],
    ['seguranca', 'Estoque de segurança'],
    ['fornecedor', 'Fornecedor'],
    ['local', 'Localização'],
    ['obs', 'Observações'],
    ['codBarras', 'Código de barras'],
  ];

  function abrirImport(arquivo) {
    if (arquivo) { importarArquivo(arquivo); return; }
    const inp = $('#fileImport');
    if (inp) { inp.value = ''; inp.click(); }
  }

  async function importarArquivo(file) {
    if (!file) return;
    if (!/\.(xlsx|xls|csv|txt)$/i.test(file.name)) {
      toast('Formato não suportado', 'Use um arquivo .xlsx, .xls ou .csv.', 'err');
      return;
    }
    let parsed;
    try {
      parsed = await IMP.readFile(file);
    } catch (e) {
      console.error(e);
      toast('Não foi possível ler o arquivo', e && e.message ? e.message : 'Verifique se a planilha está correta.', 'err');
      return;
    }
    if (!parsed.rows.length) { toast('Planilha vazia', 'Nenhuma linha de dados encontrada em ' + parsed.sheet + '.', 'warn'); return; }
    abrirAssistente(parsed);
  }

  function abrirAssistente(parsed) {
    let pv = IMP.preview(state.db, parsed);
    const corpo = '<div class="imp-steps"><span class="on">1 · Arquivo</span><span class="on">2 · Colunas</span><span>3 · Confirmar</span></div>' +
      '<p class="imp-file"><b>' + esc(parsed.filename) + '</b> · aba <b>' + esc(parsed.sheet) + '</b> · ' + plural(parsed.rows.length, 'linha', 'linhas') +
      (parsed.truncado ? ' <span class="pill amber">limitado a ' + IMP.MAX_LINHAS + ' linhas</span>' : '') + '</p>' +
      '<div class="imp-map"><table class="tbl tbl-mini"><thead><tr><th>Coluna na planilha</th><th>Campo no sistema</th><th>Exemplo</th></tr></thead><tbody>' +
      parsed.headers.map((h, i) => '<tr><td><b>' + esc(h || '(vazia)') + '</b></td><td><select data-col="' + i + '" aria-label="Campo da coluna ' + esc(h) + '">' +
        CAMPOS_IMPORT.map(([v, t]) => '<option value="' + v + '"' + (parsed.mapping[i] === v ? ' selected' : '') + '>' + t + '</option>').join('') +
        '</select></td><td class="muted imp-sample">' + esc(String(parsed.rows[0] && parsed.rows[0][i] != null ? parsed.rows[0][i] : '')) + '</td></tr>').join('') +
      '</tbody></table></div>' +
      '<div class="imp-preview" id="impPreview"></div>' +
      '<div class="imp-opts">' +
      '<label class="radio"><input type="radio" name="modo" value="merge" checked> <span><b>Mesclar</b> — atualiza os existentes e adiciona novos</span></label>' +
      '<label class="radio"><input type="radio" name="modo" value="replace"> <span><b>Substituir tudo</b> — apaga o catálogo atual (com histórico)</span></label>' +
      '<label class="check"><input type="checkbox" name="atualizarCusto" checked> <span>Atualizar preço de custo dos produtos existentes</span></label>' +
      '<label class="check"><input type="checkbox" name="ajustarEstoque"> <span>Ajustar o saldo dos existentes para o valor da planilha</span></label>' +
      '</div>';

    const m = modal('Importar planilha', 'Confira o mapeamento antes de aplicar', corpo,
      '<button class="btn btn-outline" data-close type="button">Cancelar</button>' +
      '<button class="btn btn-primary" data-apply type="button">Importar</button>', { wide: true });

    const alvo = m.el.querySelector('#impPreview');
    const aplicarBtn = m.el.querySelector('[data-apply]');

    const calcular = () => { pv = IMP.preview(state.db, parsed); desenhar(); };

    function desenhar() {
      const total = pv.novos.length + pv.atualizados.length + pv.iguais.length;
      alvo.innerHTML = '<div class="imp-counts">' +
        '<span class="chip green">' + plural(pv.novos.length, 'novo', 'novos') + '</span>' +
        '<span class="chip blue">' + plural(pv.atualizados.length, 'atualizado', 'atualizados') + '</span>' +
        '<span class="chip">' + pv.iguais.length + ' sem mudança</span>' +
        (pv.duplicados.length ? '<span class="chip amber">' + plural(pv.duplicados.length, 'duplicado ignorado', 'duplicados ignorados') + '</span>' : '') +
        (pv.erros.length ? '<span class="chip red">' + pv.erros.length + ' com erro</span>' : '') +
        '</div>' +
        (pv.novos.length ? '<p class="imp-hint">Primeiros novos: ' + pv.novos.slice(0, 4).map((x) => esc(x.nome)).join(', ') + (pv.novos.length > 4 ? '…' : '') + '</p>' : '') +
        (pv.erros.length ? '<ul class="imp-erros">' + pv.erros.slice(0, 5).map((e) => '<li>' + esc(e) + '</li>').join('') + '</ul>' : '');
      aplicarBtn.disabled = total === 0;
      aplicarBtn.textContent = total ? 'Importar ' + plural(total, 'item', 'itens') : 'Nada para importar';
    }

    m.el.querySelectorAll('select[data-col]').forEach((sel) => {
      sel.onchange = () => {
        parsed.mapping[+sel.dataset.col] = sel.value;
        // remove campos duplicados mantendo a primeira coluna
        const vistos = new Set();
        parsed.mapping = parsed.mapping.map((f, i) => {
          if (!f) return '';
          if (vistos.has(f)) return '';
          vistos.add(f);
          return f;
        });
        m.el.querySelectorAll('select[data-col]').forEach((s2, i) => { s2.value = parsed.mapping[i] || ''; });
        calcular();
      };
    });

    aplicarBtn.onclick = () => {
      const modo = (m.el.querySelector('[name=modo]:checked') || {}).value || 'merge';
      const atualizarCusto = !!m.el.querySelector('[name=atualizarCusto]').checked;
      const ajustarEstoque = !!m.el.querySelector('[name=ajustarEstoque]').checked;
      if (modo === 'replace') {
        confirmar('Substituir todos os dados?', 'O catálogo e o histórico atuais serão apagados e substituídos pelos da planilha.', 'Substituir', true).then((ok) => { if (ok) executar(modo, atualizarCusto, ajustarEstoque); });
        return;
      }
      executar(modo, atualizarCusto, ajustarEstoque);
    };

    function executar(modo, atualizarCusto, ajustarEstoque) {
      try {
        const res = IMP.apply(state.db, pv, { modo, atualizarCusto, ajustarEstoque });
        state.db = res.state;
        commit({ immediate: true });
        m.close();
        if (state.view !== 'produtos') go('produtos'); else render();
        toast('Importação concluída', plural(res.novos, 'novo', 'novos') + ' · ' + plural(res.atualizados, 'atualizado', 'atualizados') + (res.movimentos ? ' · ' + plural(res.movimentos, 'lançamento', 'lançamentos') : ''));
      } catch (e) {
        console.error(e);
        toast('Falha na importação', e && e.message ? e.message : 'Tente novamente.', 'err');
      }
    }

    desenhar();
  }

  /* ================= backup ================= */
  function baixarBackup() {
    const pacote = {
      app: 'EstoquePro', versao: E.SCHEMA_VERSION, exportadoEm: E.nowStamp(),
      config: state.db.config, meta: state.db.meta,
      data: state.db,
    };
    const json = JSON.stringify(pacote, null, 2);
    window.ExcelExport.downloadBlob(new Blob([json], { type: 'application/json' }), 'Backup_Estoque_' + E.fileStamp() + '.json');
    toast('Backup gerado', plural(E.resumo(state.db).produtos, 'produto', 'produtos') + ' no arquivo');
  }

  function restaurarBackup(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onerror = () => toast('Não foi possível ler o arquivo', '', 'err');
    reader.onload = () => {
      let obj;
      try { obj = JSON.parse(String(reader.result)); } catch (e) { toast('JSON inválido', 'O arquivo não é um backup válido.', 'err'); return; }
      const bruto = obj && obj.data ? obj.data : obj;
      if (!bruto || !Array.isArray(bruto.produtos)) { toast('Backup inválido', 'Não encontrei a lista de produtos.', 'err'); return; }
      confirmar('Restaurar backup?', 'Os dados atuais serão substituídos por <b>' + plural(bruto.produtos.length, 'produto', 'produtos') + '</b>.', 'Restaurar', true)
        .then((ok) => {
          if (!ok) return;
          state.db = E.normalizeState(bruto);
          commit({ immediate: true });
          go('dashboard');
          toast('Backup restaurado', plural(E.resumo(state.db).produtos, 'produto carregado', 'produtos carregados'));
        });
    };
    reader.readAsText(file, 'utf-8');
  }

  function pedirArquivo(accept, cb) {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = accept;
    inp.onchange = () => { const f = inp.files && inp.files[0]; if (f) cb(f); };
    inp.click();
  }

  /* ================= configurações ================= */
  function abrirConfig() {
    const c = state.db.config;
    const bytes = new Blob([JSON.stringify(state.db)]).size;
    const corpo = '<div class="form-grid">' +
      '<div class="field full"><label>Nome da empresa</label><input name="empresa" maxlength="60" value="' + esc(c.empresa) + '"></div>' +
      campo('minimoPadrao', 'Estoque mínimo padrão', c.estoqueMinimoPadrao, { inputmode: 'decimal', hint: '(usado quando o produto não tem mínimo)' }) +
      '</div>' +
      '<p class="hint cfg-hint">Dados salvos neste navegador: <b>' + (bytes / 1024).toFixed(1).replace('.', ',') + ' KB</b> · ' + plural(state.db.produtos.length, 'produto', 'produtos') + ' · ' + plural(state.db.movimentacoes.length, 'movimentação', 'movimentações') + '. Faça backups periódicos: o armazenamento local pode ser limpo pelo navegador.</p>';
    const m = modal('Configurações', 'Preferências do aplicativo', corpo,
      '<button class="btn btn-outline" data-close type="button">Cancelar</button>' +
      '<button class="btn btn-primary" data-save type="button">Salvar</button>');
    m.el.querySelector('[data-save]').onclick = () => {
      const v = lerForm(m.el);
      state.db.config.empresa = v.empresa || 'Minha Empresa';
      state.db.config.estoqueMinimoPadrao = E.round3(E.num(v.minimoPadrao));
      state.db.config.atualizadoEm = E.nowStamp();
      commit({ immediate: true });
      m.close();
      render();
      toast('Configurações salvas', state.db.config.empresa);
    };
  }

  /* ================= eventos ================= */
  function bind() {
    document.addEventListener('click', (e) => {
      const nav = e.target.closest('.nav-item[data-view]');
      if (nav) { go(nav.dataset.view); return; }

      const seg = e.target.closest('.seg [data-days]');
      if (seg) {
        state.dias = +seg.dataset.days;
        $$('.seg [data-days]').forEach((b) => b.classList.toggle('active', b === seg));
        desenharFluxo();
        return;
      }

      const th = e.target.closest('th[data-sort]');
      if (th) {
        const chave = th.dataset.sort;
        state.ordem = { chave, dir: state.ordem.chave === chave ? -state.ordem.dir : 1 };
        renderProdutos();
        return;
      }

      const edit = e.target.closest('[data-edit]');
      if (edit) { abrirProduto(edit.dataset.edit); return; }

      const buy = e.target.closest('[data-buy]');
      if (buy) {
        const p = E.planoCompras(state.db, 30).find((x) => x.id === buy.dataset.buy);
        if (p && p.comprar) abrirMov(p.id, 'entrada', { qtd: p.comprar, custo: p.custo, motivo: 'Compra' });
        return;
      }

      const mov = e.target.closest('[data-mov]');
      if (mov) { abrirMov(mov.dataset.mov, mov.dataset.movTipo || 'saida'); return; }

      const delmov = e.target.closest('[data-delmov]');
      if (delmov) { excluirMov(delmov.dataset.delmov); return; }

      if (e.target.closest('[data-action=go-alertas]')) { go('compras'); return; }
      if (e.target.closest('#btnCsv')) { exportarCsv(); return; }
      if (e.target.closest('#btnMaisMovs')) { state.limiteMovs += 200; renderMovs(); return; }

      const row = e.target.closest('tr[data-row]');
      if (row) { abrirDrawer(row.dataset.row); return; }
    });

    const on = (sel, evt, fn) => { const n = $(sel); if (n) n.addEventListener(evt, fn); };

    on('#btnImport', 'click', () => abrirImport());
    on('#btnImportHero', 'click', () => abrirImport());
    on('#btnExport', 'click', exportar);
    on('#btnExportHero', 'click', exportar);
    on('#btnComprasExcel', 'click', exportar);
    on('#cBusca', 'input', (e) => { state.cBusca = e.target.value; renderCompras(); });
    on('#cStatus', 'change', (e) => { state.cStatus = e.target.value; renderCompras(); });
    on('#btnNovaMov', 'click', () => abrirMov());
    on('#btnNovaMov2', 'click', () => abrirMov());
    on('#btnNovoProduto', 'click', () => abrirProduto());
    on('#btnConfig', 'click', abrirConfig);
    on('#btnBackup', 'click', baixarBackup);
    on('#btnRestore', 'click', () => pedirArquivo('.json,application/json', restaurarBackup));
    on('#btnModelo', 'click', async (e) => {
      e.preventDefault();
      try { await window.ExcelExport.downloadTemplate(); toast('Modelo baixado', 'Preencha e arraste de volta para importar.'); }
      catch (err) { toast('Falha ao gerar o modelo', String(err && err.message || err), 'err'); }
    });
    on('#btnDemo', 'click', () => {
      confirmar('Carregar dados de exemplo?', 'Os dados atuais serão substituídos por um catálogo fictício com 90 dias de movimentações.', 'Carregar', false)
        .then((ok) => { if (!ok) return; state.db = E.demoState(); commit({ immediate: true }); go('dashboard'); toast('Dados de exemplo carregados', E.resumo(state.db).produtos + ' produtos'); });
    });
    on('#btnReset', 'click', () => {
      confirmar('Limpar todos os dados?', 'O catálogo, o histórico e as configurações serão apagados deste navegador. Baixe um backup antes.', 'Apagar tudo', true)
        .then((ok) => {
          if (!ok) return;
          E.clearStorage();
          state.db = E.emptyState();
          commit({ immediate: true });
          go('dashboard');
          toast('Dados apagados', 'O aplicativo está pronto para um novo começo.');
        });
    });
    on('#fab', 'click', () => abrirMov());
    on('#btnMenu', 'click', () => {
      const sb = $('#sidebar'), sc = $('#scrim');
      if (sb) sb.classList.toggle('open');
      if (sc) sc.classList.toggle('show');
    });
    on('#scrim', 'click', fecharMenu);
    on('#drawerScrim', 'click', fecharDrawer);

    on('#globalSearch', 'input', (e) => {
      state.busca = e.target.value;
      if (state.view !== 'produtos' && state.busca) go('produtos');
      else if (state.view === 'produtos') renderProdutos();
    });
    on('#globalSearch', 'keydown', (e) => {
      if (e.key === 'Escape') { e.target.value = ''; state.busca = ''; render(); }
      if (e.key === 'Enter' && state.view !== 'produtos') go('produtos');
    });
    on('#fBusca', 'input', (e) => { state.busca = e.target.value; renderProdutos(); });
    on('#fCategoria', 'change', (e) => { state.fCategoria = e.target.value; renderProdutos(); });
    on('#fStatus', 'change', (e) => { state.fStatus = e.target.value; renderProdutos(); });
    on('#mTipo', 'change', (e) => { state.mTipo = e.target.value; state.limiteMovs = 200; renderMovs(); });
    on('#mDe', 'change', (e) => { state.mDe = e.target.value; state.limiteMovs = 200; renderMovs(); });
    on('#mAte', 'change', (e) => { state.mAte = e.target.value; state.limiteMovs = 200; renderMovs(); });

    const dz = $('#dropZone');
    const file = $('#fileImport');
    if (dz) {
      dz.addEventListener('click', () => abrirImport());
      dz.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); abrirImport(); } });
      ['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('over'); }));
      ['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('over'); }));
      dz.addEventListener('drop', (e) => {
        const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
        if (f) importarArquivo(f);
      });
    }
    if (file) file.addEventListener('change', () => { const f = file.files && file.files[0]; if (f) importarArquivo(f); });

    document.addEventListener('keydown', (e) => {
      const digitando = /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement && document.activeElement.tagName);
      if (e.key === 'Escape' && !modalAberto) fecharDrawer();
      if (digitando || modalAberto) return;
      if (e.key === '/') { e.preventDefault(); const g = $('#globalSearch'); if (g) g.focus(); }
      if (e.key === 'n' || e.key === 'N') { e.preventDefault(); abrirMov(); }
    });

    window.addEventListener('hashchange', () => {
      const v = (location.hash || '').replace('#', '');
      if (v && v !== state.view && TITULOS[v]) go(v);
    });
  }

  /* ================= inicialização ================= */
  function boot() {
    const salvo = E.load();
    state.db = salvo || E.demoState();
    if (!salvo) {
      commit({ immediate: true });
      setTimeout(() => toast('Bem-vindo ao EstoquePro', 'Carregamos dados de exemplo. Use “Limpar todos os dados” para começar do zero.'), 700);
    }
    bind();
    const inicial = (location.hash || '').replace('#', '');
    state.view = TITULOS[inicial] ? inicial : 'dashboard';
    $$('.view').forEach((s) => s.classList.toggle('active', s.id === 'view-' + state.view));
    $$('.nav-item').forEach((b) => b.classList.toggle('active', b.dataset.view === state.view));
    const t = TITULOS[state.view];
    if ($('#viewTitle')) $('#viewTitle').textContent = t[0];
    if ($('#viewSub')) $('#viewSub').textContent = t[1];
    render();
    let resizeT = null;
    window.addEventListener('resize', () => { clearTimeout(resizeT); resizeT = setTimeout(() => render(), 180); });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();