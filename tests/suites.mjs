import { suite } from './harness.mjs';

const P1 = (id, nome, extra) => Object.assign({
  id, sku: id.toUpperCase(), nome, categoria: 'Geral', unidade: 'UN',
  custo: 10, preco: 20, minimo: 5, fornecedor: '', local: '', obs: '', ativo: true, criadoEm: '2026-01-01',
}, extra);

export const suites = [
  suite('store · números e datas', ({ ctx, t, E, espera }) => {
    t('num aceita pt-BR, en-US e negativos', () => {
      espera.igual(E.num('R$ 1.234,56'), 1234.56, 'pt-BR');
      espera.igual(E.num('1,234.56'), 1234.56, 'en-US');
      espera.igual(E.num('1.234'), 1234, 'milhar');
      espera.igual(E.num('(12,50)'), -12.5, 'parênteses');
      espera.igual(E.num(''), 0, 'vazio');
      espera.igual(E.num('abc'), 0, 'texto');
      espera.igual(E.num(7.5), 7.5, 'número');
    });
    t('parseDate cobre ISO, BR, Date e serial', () => {
      espera.igual(E.parseDate('2026-03-09'), '2026-03-09', 'ISO');
      espera.igual(E.parseDate('09/03/2026'), '2026-03-09', 'BR');
      espera.igual(E.parseDate('09-03-26'), '2026-03-09', 'ano curto');
      espera.igual(E.parseDate(new Date(2026, 2, 9)), '2026-03-09', 'Date');
      espera.igual(E.parseDate('31/02/2026'), '', 'data inválida');
      espera.igual(E.parseDate(46090), '2026-03-09', 'serial Excel');
      espera.igual(E.parseDate(''), '', 'vazio');
    });
    t('normalizeHeader remove acentos e caixa', () => {
      espera.igual(E.normalizeHeader('  Preço de Venda  '), 'preco de venda', 'acentos');
    });
  }),

  suite('store · normalização e saldos', ({ t, E, espera }) => {
    t('preserva o sinal de ajustes e descarta órfãos', () => {
      const st = E.normalizeState({
        produtos: [{ id: 'p1', nome: 'A', sku: 'A' }],
        movimentacoes: [
          { id: 'm1', produtoId: 'p1', tipo: 'entrada', qtd: 10, data: '2026-01-01' },
          { id: 'm2', produtoId: 'p1', tipo: 'ajuste', qtd: -3, data: '2026-01-02' },
          { id: 'm3', produtoId: 'fantasma', tipo: 'entrada', qtd: 99, data: '2026-01-03' },
          { id: 'm4', produtoId: 'p1', tipo: 'saida', qtd: -4, data: '2026-01-04' },
        ],
      });
      espera.igual(st.movimentacoes.length, 3, 'órfão removido');
      espera.igual(st.movimentacoes.find((m) => m.id === 'm2').qtd, -3, 'ajuste negativo');
      espera.igual(st.movimentacoes.find((m) => m.id === 'm4').qtd, 4, 'saída sempre positiva');
      const cat = E.catalogo(st);
      espera.igual(cat[0].saldo, 3, 'saldo 10 - 3 - 4');
    });
    t('calcula status, valores e mínimo padrão', () => {
      const st = E.normalizeState({
        config: { estoqueMinimoPadrao: 4 },
        produtos: [P1('p1', 'Zerado'), P1('p2', 'Baixo'), P1('p3', 'Ok')],
        movimentacoes: [
          { produtoId: 'p2', tipo: 'entrada', qtd: 3, data: '2026-01-01' },
          { produtoId: 'p3', tipo: 'entrada', qtd: 30, data: '2026-01-01' },
        ],
      });
      const [zerado, baixo, ok] = E.catalogo(st);
      espera.igual(zerado.status, 'zerado', 'sem saldo');
      espera.igual(baixo.status, 'baixo', 'abaixo do mínimo');
      espera.igual(ok.status, 'ok', 'acima do mínimo');
      espera.igual(ok.minimo, 5, 'mínimo do produto prevalece');
      espera.igual(ok.valorCusto, 300, 'valor a custo');
      espera.igual(ok.valorVenda, 600, 'valor a venda');
    });
    t('aceita foto válida e descarta conteúdo perigoso ou gigante', () => {
      const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
      const st = E.normalizeState({
        produtos: [
          P1('p1', 'Com foto', { img: PNG }),
          P1('p2', 'Sem foto'),
          P1('p3', 'Script', { img: 'javascript:alert(1)' }),
          P1('p4', 'Gigante', { img: PNG + 'A'.repeat(E.LIMITES.img) }),
        ],
      });
      espera.igual(st.produtos[0].img, PNG, 'data URL preservada');
      espera.igual(st.produtos[1].img, '', 'sem foto vira vazio');
      espera.igual(st.produtos[2].img, '', 'esquema inválido descartado');
      espera.igual(st.produtos[3].img, '', 'acima do limite descartado');
      const ida = JSON.parse(JSON.stringify(st));
      espera.igual(E.normalizeState(ida).produtos[0].img, PNG, 'foto sobrevive ao round-trip');
    });

    t('catalogo(id, ate) ignora movimentos futuros', () => {
      const st = E.normalizeState({
        produtos: [P1('p1', 'A')],
        movimentacoes: [
          { produtoId: 'p1', tipo: 'entrada', qtd: 5, data: '2026-01-10' },
          { produtoId: 'p1', tipo: 'entrada', qtd: 7, data: '2026-02-10' },
        ],
      });
      espera.igual(E.catalogo(st, '2026-01-31')[0].saldo, 5, 'até 31/01');
      espera.igual(E.catalogo(st)[0].saldo, 12, 'saldo total');
    });
    t('resumo consolida indicadores', () => {
      const st = E.normalizeState({
        produtos: [P1('p1', 'A'), P1('p2', 'B')],
        movimentacoes: [{ produtoId: 'p1', tipo: 'entrada', qtd: 2, data: '2026-01-01' }],
      });
      const r = E.resumo(st);
      espera.igual(r.produtos, 2, 'produtos');
      espera.igual(r.unidades, 2, 'unidades');
      espera.igual(r.valorCusto, 20, 'capital');
      espera.igual(r.baixo + r.zerado, 2, 'alertas');
    });
  }),

  suite('store · persistência', ({ ctx, t, E, espera }) => {
    t('save/load preservam os dados', () => {
      const st = E.demoState();
      const antes = st.movimentacoes.length;
      espera.ok(E.save(st).ok, 'save');
      const lido = E.load();
      espera.igual(lido.produtos.length, st.produtos.length, 'produtos');
      espera.igual(lido.movimentacoes.length, antes, 'movimentações');
      espera.ok(!!lido.meta.atualizadoEm, 'timestamp de atualização');
    });
    t('load devolve null com JSON corrompido', () => {
      ctx.localStorage.setItem(E.STORE_KEY, '{quebrado');
      espera.igual(E.load(), null, 'corrompido');
    });
    t('save reporta quota cheia sem lançar', () => {
      const st = E.demoState();
      espera.igual(E.save(st).ok, true, 'gravação normal');
      const original = ctx.localStorage.setItem;
      ctx.localStorage.setItem = () => { const e = new Error('quota'); e.name = 'QuotaExceededError'; throw e; };
      const res = E.save(st);
      ctx.localStorage.setItem = original;
      espera.igual(res.ok, false, 'falha detectada');
      espera.ok(/cheio/i.test(res.erro || ''), 'mensagem orienta o usuário: ' + res.erro);
    });
  }),

  suite('analytics', ({ t, E, A, espera }) => {
    const montar = () => E.normalizeState({
      produtos: [P1('p1', 'A', { categoria: 'X' }), P1('p2', 'B', { categoria: 'Y' })],
      movimentacoes: [
        { produtoId: 'p1', tipo: 'entrada', qtd: 100, data: E.today() },
        { produtoId: 'p1', tipo: 'saida', qtd: 10, data: E.today(), preco: 20 },
        { produtoId: 'p2', tipo: 'entrada', qtd: 50, data: E.today() },
        { produtoId: 'p2', tipo: 'saida', qtd: 5, data: E.today() },
      ],
    });

    t('fluxoDiario soma entradas e saídas do dia', () => {
      const st = montar();
      const f = A.fluxoDiario(st, 7);
      espera.igual(f.labels.length, 7, 'dias');
      espera.igual(f.entradas[6], 150, 'entradas hoje');
      espera.igual(f.saidas[6], 15, 'saídas hoje');
    });
    t('receitaCategoria usa o preço do movimento', () => {
      const r = A.receitaCategoria(montar(), 30);
      espera.igual(r[0].label, 'X', 'categoria líder');
      espera.igual(r[0].value, 200, 'receita X');
      espera.igual(r[1].value, 100, 'receita Y (preço do produto)');
    });
    t('curvaABC classifica por valor acumulado', () => {
      const cat = E.catalogo(montar());
      const abc = A.curvaABC(cat);
      espera.igual(abc.linhas.length, 2, 'linhas');
      espera.igual(abc.classes.A.itens.length, 1, 'classe A');
      espera.igual(abc.classes.A.itens[0], 'p1', 'maior valor');
      espera.igual(abc.total, 1350, 'total 900 + 450');
    });
    t('previsao calcula cobertura em dias', () => {
      const st = montar();
      const p1 = A.previsao(st, 30).find((p) => p.id === 'p1');
      espera.igual(p1.saldo, 90, 'saldo');
      espera.perto(p1.mediaDiaria, 10 / 30, 'média diária', 1e-3);
      espera.igual(p1.diasRestantes, 270, 'cobertura');
    });
    t('resumoMensal agrega o mês corrente', () => {
      const m = A.resumoMensal(montar(), 3);
      const ultimo = m[m.length - 1];
      espera.igual(ultimo.entradas, 150, 'entradas');
      espera.igual(ultimo.saidas, 15, 'saídas');
      espera.igual(ultimo.receita, 300, 'receita');
    });
  }),

  suite('compras · ponto de pedido e sugestão', ({ t, E, espera }) => {
    const montar = (produtos, movs) => E.normalizeState({ produtos, movimentacoes: movs || [] });

    t('normaliza prazo padrão e limites de segurança', () => {
      const st = montar([
        P1('p1', 'Sem prazo'),
        P1('p2', 'Prazo inválido', { leadTime: -3, seguranca: -1 }),
        P1('p3', 'Prazo gigante', { leadTime: 999, seguranca: 50 }),
      ]);
      espera.igual(st.produtos[0].leadTime, 7, 'padrão de 7 dias');
      espera.igual(st.produtos[0].seguranca, 0, 'segurança padrão');
      espera.igual(st.produtos[1].leadTime, 0, 'prazo negativo vira zero');
      espera.igual(st.produtos[1].seguranca, 0, 'segurança negativa vira zero');
      espera.igual(st.produtos[2].leadTime, 365, 'prazo limitado a 365');
      espera.igual(st.produtos[2].seguranca, 50, 'segurança preservada');
    });

    t('sem vendas: repõe o dobro do mínimo e marca ruptura', () => {
      const st = montar([P1('cabo', 'Cabo HDMI', { minimo: 100, leadTime: 7, seguranca: 20, custo: 9.9 })]);
      const p = E.planoCompras(st, 30).find((x) => x.id === 'cabo');
      espera.igual(p.mediaDiaria, 0, 'sem consumo');
      espera.igual(p.ponto, 100, 'ponto = mínimo');
      espera.igual(p.alvo, 200, 'alvo = mínimo x 2');
      espera.igual(p.comprar, 200, 'sugestão de 200');
      espera.igual(p.custoCompra, 1980, 'custo da compra');
      espera.igual(p.urgencia, 'ruptura', 'saldo zero');
      espera.igual(p.pedirEm, E.today(), 'pedir hoje');
      espera.igual(p.entregaEm, E.somarDiasISO(E.today(), 7), 'entrega em 7 dias');
    });

    t('com vendas: ponto cobre prazo e segurança', () => {
      const st = montar(
        [P1('p1', 'Giro alto', { minimo: 10, leadTime: 10, seguranca: 5, custo: 2 })],
        [
          { produtoId: 'p1', tipo: 'entrada', qtd: 330, data: E.today() },
          { produtoId: 'p1', tipo: 'saida', qtd: 300, data: E.today() },
        ],
      );
      const p = E.planoCompras(st, 30).find((x) => x.id === 'p1');
      espera.igual(p.saldo, 30, 'saldo');
      espera.igual(p.mediaDiaria, 10, 'consumo diário');
      espera.igual(p.ponto, 105, '10 x 10 + 5');
      espera.igual(p.alvo, 405, '10 x 40 + 5');
      espera.igual(p.comprar, 375, '405 - 30');
      espera.igual(p.custoCompra, 750, '375 x 2');
      espera.igual(p.urgencia, 'comprar', 'abaixo do ponto com saldo');
    });

    t('acima do ponto: não compra e agenda a próxima decisão', () => {
      const st = montar(
        [P1('p1', 'Tranquilo', { minimo: 10, leadTime: 7, seguranca: 5 })],
        [{ produtoId: 'p1', tipo: 'entrada', qtd: 50, data: E.today() }],
      );
      const p = E.planoCompras(st, 30).find((x) => x.id === 'p1');
      espera.igual(p.comprar, 0, 'sem compra');
      espera.igual(p.urgencia, 'ok', 'em ordem');
      espera.igual(p.pedirEm, '', 'sem data de pedido');
      espera.igual(p.entregaEm, '', 'sem entrega');
    });

    t('faixa de atenção fica entre o ponto e 20% acima', () => {
      const st = montar(
        [P1('p1', 'Atenção', { minimo: 10, leadTime: 7, seguranca: 5 })],
        [{ produtoId: 'p1', tipo: 'entrada', qtd: 11, data: E.today() }],
      );
      const p = E.planoCompras(st, 30).find((x) => x.id === 'p1');
      espera.igual(p.comprar, 0, 'ainda não compra');
      espera.igual(p.urgencia, 'atencao', 'monitorar');
    });

    t('somarDiasISO atravessa mês e ano', () => {
      espera.igual(E.somarDiasISO('2026-12-28', 7), '2027-01-04', 'virada de ano');
      espera.igual(E.somarDiasISO('2026-03-01', -1), '2026-02-28', 'volta de mês');
    });
  }),

  suite('import', ({ ctx, t, E, I, espera }) => {
    const csv = 'SKU;Produto;Categoria;Unidade;Custo;Preço de venda;Estoque;Estoque mínimo;Fornecedor\n' +
      'A-1;Produto A;Geral;UN;10,50;20,00;5;2;Fornecedor X\n' +
      'A-2;Produto B;Geral;CX;5;9,90;0;;\n' +
      'A-2;Duplicado;Geral;UN;1;1;1;1;\n';

    t('parse detecta separador, cabeçalho e acentos', () => {
      const p = I.parse(csv, 'x.csv');
      espera.igual(p.sheet, 'Sheet1', 'aba');
      espera.igual(p.headers.length, 9, 'colunas');
      espera.igual(p.rows.length, 3, 'três linhas de dados');
      espera.ok(p.mapping.includes('nome') && p.mapping.includes('preco'), 'mapeamento');
    });

    t('preview separa novos, atualizados e duplicados', () => {
      const st = E.normalizeState({ produtos: [P1('p1', 'Produto A')], movimentacoes: [] });
      st.produtos[0].sku = 'A-1';
      const p = I.parse(csv, 'x.csv');
      const pv = I.preview(st, p);
      espera.igual(pv.itens.length, 3, 'itens lidos');
      espera.igual(pv.duplicados.length, 1, 'duplicado');
      espera.igual(pv.atualizados.length, 1, 'atualizado');
      espera.igual(pv.novos.length, 1, 'novo');
    });

    t('apply cria movimentos e retorna o novo estado', () => {
      const st = E.normalizeState({ produtos: [], movimentacoes: [] });
      const pv = I.preview(st, I.parse(csv, 'x.csv'));
      const res = I.apply(st, pv, { modo: 'merge' });
      espera.igual(res.novos, 2, 'dois novos');
      espera.igual(res.state.produtos.length, 2, 'produtos');
      espera.igual(res.state.movimentacoes.length, 1, 'só o saldo inicial de A-1');
      espera.ok(!res.state.movimentos, 'sem propriedade órfã');
      espera.igual(res.state.produtos[0].custo, 10.5, 'custo pt-BR');
    });

    t('preserva local e observações vindos da planilha', () => {
      const c = 'SKU;Produto;Local;Observações\nZ-9;Produto Z;Corredor 3;Chega na terça';
      const st = E.normalizeState({ produtos: [], movimentacoes: [] });
      const res = I.apply(st, I.preview(st, I.parse(c, 'z.csv')), { modo: 'merge' });
      const prod = res.state.produtos[0];
      espera.igual(prod.local, 'Corredor 3', 'local importado');
      espera.igual(prod.obs, 'Chega na terça', 'observação importada');
    });

    t('importa prazo de entrega e estoque de segurança', () => {
      const c = 'SKU;Produto;Prazo (dias);Segurança\nX-1;Produto X;12;5';
      const st = E.normalizeState({ produtos: [], movimentacoes: [] });
      const pv = I.preview(st, I.parse(c, 'x.csv'));
      espera.igual(pv.itens[0].leadTime, 12, 'prazo lido');
      espera.igual(pv.itens[0].seguranca, 5, 'segurança lida');
      const res = I.apply(st, pv, { modo: 'merge' });
      espera.igual(res.state.produtos[0].leadTime, 12, 'prazo aplicado');
      espera.igual(res.state.produtos[0].seguranca, 5, 'segurança aplicada');
    });

    t('importação preserva a foto já cadastrada', () => {
      const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
      const st = E.normalizeState({ produtos: [P1('p1', 'Produto Z', { sku: 'Z-9', img: PNG })], movimentacoes: [] });
      const c = 'SKU;Produto;Custo\nZ-9;Produto Z;15,5';
      const res = I.apply(st, I.preview(st, I.parse(c, 'z.csv')), { modo: 'merge' });
      espera.igual(res.state.produtos.length, 1, 'não duplica');
      espera.igual(res.state.produtos[0].img, PNG, 'foto mantida após importar');
      espera.igual(res.state.produtos[0].custo, 15.5, 'custo atualizado');
    });

    t('apply replace limpa catálogo e histórico', () => {
      const st = E.demoState();
      const pv = I.preview(st, I.parse(csv, 'x.csv'));
      const res = I.apply(st, pv, { modo: 'replace' });
      espera.igual(res.state.produtos.length, 2, 'somente os da planilha');
      espera.igual(res.state.movimentacoes.length, 1, 'histórico limpo');
    });

    t('ajustarEstoque gera ajuste com sinal correto', () => {
      const st = E.normalizeState({ produtos: [P1('p1', 'Produto A')], movimentacoes: [] });
      st.produtos[0].sku = 'A-1';
      st.movimentacoes.push({ produtoId: 'p1', tipo: 'entrada', qtd: 9, data: E.today() });
      const pv = I.preview(st, I.parse(csv, 'x.csv'));
      const res = I.apply(st, pv, { modo: 'merge', ajustarEstoque: true });
      const ajuste = res.state.movimentacoes.find((m) => m.tipo === 'ajuste' && m.produtoId === 'p1');
      espera.igual(ajuste.qtd, -4, '9 → 5');
      espera.igual(E.catalogo(res.state).find((p) => p.id === 'p1').saldo, 5, 'saldo final');
    });

    t('arquivo sem coluna de produto lança erro claro', () => {
      const e = espera.lanca(() => I.parse('a;b;c\n1;2;3', 'y.csv'), 'planilha inválida');
      espera.ok(/colunas de produto/i.test(e.message), 'mensagem: ' + e.message);
    });
  }),
];