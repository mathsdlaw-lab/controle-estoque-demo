/* ============================================================
   import.js — leitura de XLSX/CSV, mapeamento de colunas e fusão
   Depende de: store.js, lib/xlsx.full.min.js
   ============================================================ */
(function (global) {
  'use strict';
  const E = global.Estoque;
  const X = global.XLSX;
  const MAX_BYTES = 25 * 1024 * 1024;
  const MAX_LINHAS = 20000;

  const ALIASES = {
    sku: ['sku', 'codigo', 'cod', 'codproduto', 'codigoproduto', 'codigointerno', 'referencia', 'ref', 'id', 'item', 'codigodebarras', 'ean'],
    nome: ['produto', 'nome', 'nomeproduto', 'descricao', 'item', 'mercadoria', 'nome do produto', 'descricao do produto'],
    categoria: ['categoria', 'grupo', 'familia', 'secao', 'departamento', 'linha'],
    unidade: ['unidade', 'un', 'und', 'unid', 'um', 'medida'],
    custo: ['custo unit', 'custo unitario', 'custo', 'preco de custo', 'valor de custo', 'preco custo', 'cmp', 'custo medio'],
    preco: ['preco de venda', 'preco venda', 'preco', 'valor de venda', 'valor venda', 'pvp', 'venda'],
    estoque: ['estoque', 'quantidade', 'qtd', 'saldo', 'estoque atual', 'qtd atual', 'quantidade em estoque', 'qtd estoque'],
    minimo: ['estoque minimo', 'minimo', 'min', 'qtd minima', 'estoque min'],
    leadTime: ['prazo de entrega', 'prazo entrega', 'prazo', 'lead time', 'dias de entrega'],
    seguranca: ['estoque de seguranca', 'seguranca', 'estoque seguranca'],
    fornecedor: ['fornecedor', 'fabricante', 'marca', 'distribuidor'],
    local: ['local', 'localizacao', 'endereco', 'prateleira', 'deposito', 'posicao'],
    obs: ['obs', 'observacao', 'observacoes', 'nota', 'comentario'],
  };

  /** Sinônimos já normalizados, calculados uma única vez. */
  const ALIASES_NORM = Object.keys(ALIASES).reduce((acc, k) => {
    acc[k] = ALIASES[k].map(E.normalizeHeader);
    return acc;
  }, {});

  function guessField(header) {
    const h = E.normalizeHeader(header);
    if (!h) return '';
    for (const campo of Object.keys(ALIASES_NORM)) {
      if (ALIASES_NORM[campo].includes(h)) return campo;
    }
    for (const campo of Object.keys(ALIASES_NORM)) {
      if (ALIASES_NORM[campo].some((a) => a.length > 3 && h.startsWith(a))) return campo;
    }
    if (/(estoque|saldo|qtd|quantidade)/.test(h)) return 'estoque';
    if (/(prazo|entrega|lead)/.test(h)) return 'leadTime';
    if (/(seguranca)/.test(h)) return 'seguranca';
    if (/(custo)/.test(h)) return 'custo';
    if (/(preco|venda|valor)/.test(h)) return 'preco';
    if (/(nome|produto|descri)/.test(h)) return 'nome';
    return '';
  }

  function mapear(headers) {
    const map = headers.map((h) => guessField(h));
    // evita duas colunas apontando para o mesmo campo (a primeira vence)
    const usados = new Set();
    return map.map((f) => {
      if (!f) return '';
      if (usados.has(f)) return '';
      usados.add(f);
      return f;
    });
  }

  /** Escolhe a aba com maior probabilidade de conter o catálogo. */
  function pickSheet(wb) {
    let best = null;
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) continue;
      const rows = X.utils.sheet_to_json(ws, { header: 1, raw: true, blankrows: false, defval: '' }).slice(0, 80);
      let headerRow = -1, header = null;
      for (let i = 0; i < rows.length && i < 30; i++) {
        const campos = mapear(rows[i]);
        if (campos.includes('sku') || (campos.includes('nome') && campos.includes('estoque'))) { headerRow = i; header = campos; break; }
      }
      if (headerRow < 0) continue;
      const score = 100 - headerRow * 2 + (/produto|estoque|cadastro|itens|cat[aá]logo/i.test(name) ? 30 : 0);
      if (!best || score > best.score) best = { name, score, headerRow, header, rows };
    }
    return best;
  }

  function detectSep(text) {
    const linha = (text.split(/\r?\n/).find((l) => l.trim()) || '');
    const cand = [';', ',', '\t', '|'];
    let melhor = ';', max = -1;
    for (const c of cand) {
      const n = linha.split(c).length;
      if (n > max) { max = n; melhor = c; }
    }
    return max > 1 ? melhor : ';';
  }

  function decodeBytes(buf) {
    const bytes = new Uint8Array(buf);
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch (e) {
      try { return new TextDecoder('windows-1252').decode(bytes); }
      catch (e2) { return new TextDecoder('utf-8').decode(bytes); }
    }
  }

  function readFile(file) {
    return new Promise((resolve, reject) => {
      if (file.size > MAX_BYTES) {
        reject(new Error('Arquivo muito grande (' + Math.round(file.size / 1048576) + ' MB). O limite é 25 MB.'));
        return;
      }
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Não foi possível ler o arquivo.'));
      reader.onload = () => {
        try { resolve(parse(reader.result, file.name)); } catch (err) { reject(err); }
      };
      reader.readAsArrayBuffer(file);
    });
  }

  /** Converte o conteúdo bruto em linhas + mapeamento. */
  function parse(data, filename) {
    const nome = String(filename || 'planilha');
    const csv = /\.(csv|txt)$/i.test(nome);
    let wb;
    if (csv) {
      let texto = typeof data === 'string' ? data : decodeBytes(data);
      texto = texto.replace(/^\uFEFF/, '');
      wb = X.read(texto, { type: 'string', raw: true, FS: detectSep(texto) });
    } else {
      const bytes = typeof data === 'string' ? new TextEncoder().encode(data) : new Uint8Array(data);
      wb = X.read(bytes, { type: 'array', raw: true, cellDates: true });
    }

    const picked = pickSheet(wb);
    if (!picked) throw new Error('Não encontrei as colunas de produto (nome/SKU) na planilha.');

    const headers = picked.rows[picked.headerRow].map((h) => String(h == null ? '' : h).trim());
    let rows = picked.rows.slice(picked.headerRow + 1).filter((r) => r.some((c) => String(c == null ? '' : c).trim() !== ''));
    let truncado = false;
    if (rows.length > MAX_LINHAS) { rows = rows.slice(0, MAX_LINHAS); truncado = true; }

    return {
      filename: nome,
      sheet: picked.name,
      sheetNames: wb.SheetNames.slice(),
      headers,
      mapping: picked.header,
      rows,
      truncado,
    };
  }

  function chaveItem(item) {
    return item.sku ? 'sku:' + E.normalizeHeader(item.sku) : 'nome:' + E.normalizeHeader(item.nome);
  }

  /** Compara a planilha com o estado atual, sem alterar nada. */
  function preview(state, parsed) {
    const lido = E.previewImport(parsed.rows, fieldIndex(parsed));
    const porSku = new Map();
    const porNome = new Map();
    for (const p of state.produtos) {
      if (p.sku) porSku.set(E.normalizeHeader(p.sku), p);
      porNome.set(E.normalizeHeader(p.nome), p);
    }
    const vistos = new Set();
    const novos = [], atualizados = [], iguais = [], duplicados = [];
    for (const item of lido.itens) {
      const chave = chaveItem(item);
      if (vistos.has(chave)) { duplicados.push(item); continue; }
      vistos.add(chave);
      const existente = (item.sku && porSku.get(E.normalizeHeader(item.sku))) || porNome.get(E.normalizeHeader(item.nome)) || null;
      if (!existente) { novos.push(item); continue; }
      const mudou =
        (item.nome && item.nome !== existente.nome) ||
        (item.categoria && item.categoria !== existente.categoria) ||
        (item.fornecedor && item.fornecedor !== existente.fornecedor) ||
        (item.local && item.local !== existente.local) ||
        (item.obs && item.obs !== existente.obs) ||
        (item.custo > 0 && E.round2(item.custo) !== E.round2(existente.custo)) ||
        (item.preco > 0 && E.round2(item.preco) !== E.round2(existente.preco)) ||
        (item.minimo !== '' && E.round3(item.minimo) !== E.round3(existente.minimo)) ||
        (item.leadTime !== '' && item.leadTime !== existente.leadTime) ||
        (item.seguranca !== '' && E.round3(item.seguranca) !== E.round3(existente.seguranca));
      const alvo = Object.assign({}, item, { existente: existente });
      if (mudou) atualizados.push(alvo); else iguais.push(alvo);
    }
    return { parsed, itens: lido.itens, ignoradas: lido.ignoradas, erros: lido.erros, novos, atualizados, iguais, duplicados };
  }

  /** Converte o array de mapeamento (campo por coluna) no formato do store. */
  function fieldIndex(parsed) {
    const map = {};
    parsed.mapping.forEach((campo, i) => { if (campo && map[campo] == null) map[campo] = i; });
    return map;
  }

  /**
   * Aplica a importação. Não muta o estado recebido.
   * @param {object} state
   * @param {object} pv resultado de preview()
   * @param {{modo?:'merge'|'replace', atualizarCusto?:boolean, ajustarEstoque?:boolean}} opts
   */
  function apply(state, pv, opts) {
    const o = opts || {};
    const modo = o.modo === 'replace' ? 'replace' : 'merge';
    const st = E.normalizeState(JSON.parse(JSON.stringify(state)));
    if (modo === 'replace') { st.produtos = []; st.movimentacoes = []; }

    let novos = 0, atualizados = 0, movimentos = 0;
    const vistos = new Set();
    const porSku = new Map(), porNome = new Map();
    for (const p of st.produtos) {
      if (p.sku) porSku.set(E.normalizeHeader(p.sku), p);
      porNome.set(E.normalizeHeader(p.nome), p);
    }

    for (const item of pv.itens) {
      const chave = item.sku ? 'sku:' + E.normalizeHeader(item.sku) : 'nome:' + E.normalizeHeader(item.nome);
      if (vistos.has(chave)) continue;
      vistos.add(chave);
      const existente = (item.sku && porSku.get(E.normalizeHeader(item.sku))) || porNome.get(E.normalizeHeader(item.nome)) || null;
      if (existente) {
        existente.nome = item.nome || existente.nome;
        if (item.sku) existente.sku = item.sku;
        if (item.categoria) existente.categoria = item.categoria;
        if (item.unidade) existente.unidade = String(item.unidade).toUpperCase().slice(0, 6);
        if (item.fornecedor) existente.fornecedor = item.fornecedor;
        if (item.local) existente.local = item.local;
        if (item.obs) existente.obs = item.obs;
        if (item.codBarras) existente.codBarras = item.codBarras;
        if (item.custo > 0 && o.atualizarCusto !== false) existente.custo = E.round2(item.custo);
        if (item.preco > 0) existente.preco = E.round2(item.preco);
        if (item.minimo !== '') existente.minimo = E.round3(item.minimo);
        if (item.leadTime !== '') existente.leadTime = item.leadTime;
        if (item.seguranca !== '') existente.seguranca = E.round3(item.seguranca);
        atualizados++;
        continue;
      }
      const novo = {
        id: E.uid('p'),
        sku: item.sku || '',
        nome: item.nome,
        categoria: item.categoria || 'Geral',
        unidade: String(item.unidade || 'UN').toUpperCase().slice(0, 6),
        custo: E.round2(item.custo),
        preco: E.round2(item.preco),
        minimo: item.minimo === '' ? 0 : E.round3(item.minimo),
        leadTime: item.leadTime === '' ? 7 : item.leadTime,
        seguranca: item.seguranca === '' ? 0 : E.round3(item.seguranca),
        fornecedor: item.fornecedor || '',
        local: item.local || '', obs: item.obs || '',
        codBarras: item.codBarras || '',
        ativo: true,
        criadoEm: E.today(),
      };
      st.produtos.push(novo);
      if (novo.sku) porSku.set(E.normalizeHeader(novo.sku), novo);
      porNome.set(E.normalizeHeader(novo.nome), novo);
      if (item.estoque > 0) {
        st.movimentacoes.push({
          id: E.uid('m'), data: E.today(), tipo: E.MOV.ENTRADA, produtoId: novo.id,
          qtd: item.estoque, custo: novo.custo, preco: 0,
          motivo: 'Saldo inicial (importação)', doc: '', obs: '',
          criadoEm: E.nowStamp(), origem: 'importacao',
        });
        movimentos++;
      }
      novos++;
    }

    if (o.ajustarEstoque) {
      const saldo = E.saldoPorProduto(st).saldo;
      for (const item of pv.itens) {
        if (vistos.has(item.sku ? 'sku:' + E.normalizeHeader(item.sku) : 'nome:' + E.normalizeHeader(item.nome)) === false) continue;
        if (!item.estoque && item.estoque !== 0) continue;
        const p = (item.sku && porSku.get(E.normalizeHeader(item.sku))) || porNome.get(E.normalizeHeader(item.nome));
        if (!p) continue;
        const atual = E.round3(saldo.get(p.id) || 0);
        const dif = E.round3(item.estoque - atual);
        if (!dif) continue;
        st.movimentacoes.push({
          id: E.uid('m'), data: E.today(), tipo: E.MOV.AJUSTE, produtoId: p.id,
          qtd: dif, custo: 0, preco: 0,
          motivo: 'Ajuste por importação', doc: '', obs: '',
          criadoEm: E.nowStamp(), origem: 'importacao',
        });
        saldo.set(p.id, item.estoque);
        movimentos++;
      }
    }

    st.movimentacoes.sort((a, b) => (a.data || '').localeCompare(b.data || '') || (a.criadoEm || '').localeCompare(b.criadoEm || ''));
    st.meta = Object.assign({}, st.meta, { atualizadoEm: E.nowStamp() });
    return { state: st, novos, atualizados, movimentos, total: pv.itens.length };
  }

  global.Importar = { readFile, parse, preview, apply, guessField, mapear, fieldIndex, pickSheet, ALIASES, MAX_BYTES, MAX_LINHAS };
})(typeof window !== 'undefined' ? window : globalThis);