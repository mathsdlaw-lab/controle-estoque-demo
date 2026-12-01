import { suite, criarContexto, carregar, RAIZ } from './harness.mjs';
import fs from 'node:fs';
import path from 'node:path';


/* Leitor independente do diretório central: valida tamanho e CRC de cada entrada. */
async function auditarZip(bytes, arquivos) {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= 0; i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('sem EOCD');
  const total = dv.getUint16(eocd + 10, true);
  let off = dv.getUint32(eocd + 16, true);
  const dec = new TextDecoder('utf-8');
  const tabela = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; tabela[n] = c >>> 0; }
  const crc = (b) => { let c = 0xFFFFFFFF; for (const x of b) c = tabela[(c ^ x) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  const problemas = [];
  for (let n = 0; n < total; n++) {
    if (dv.getUint32(off, true) !== 0x02014b50) { problemas.push('assinatura central inválida'); break; }
    const crcEsp = dv.getUint32(off + 16, true);
    const csize = dv.getUint32(off + 20, true);
    const usize = dv.getUint32(off + 24, true);
    const nlen = dv.getUint16(off + 28, true), xlen = dv.getUint16(off + 30, true), clen = dv.getUint16(off + 32, true);
    const nome = dec.decode(bytes.subarray(off + 46, off + 46 + nlen));
    const lho = dv.getUint32(off + 42, true);
    const inicio = lho + 30 + dv.getUint16(lho + 26, true) + dv.getUint16(lho + 28, true);
    const dados = bytes.slice(inicio, inicio + csize);
    const metodo = dv.getUint16(off + 10, true);
    let original;
    if (metodo === 8) {
      const fluxo = new Blob([dados]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      original = new Uint8Array(await new Response(fluxo).arrayBuffer());
    } else original = dados;
    if (usize !== original.length) problemas.push(nome + ': tamanho ' + usize + ' != ' + original.length);
    if (crcEsp !== crc(original)) problemas.push(nome + ': crc');
    off += 46 + nlen + xlen + clen;
  }
  return problemas;
}

export const suitesExcel = [
  suite('excel · workbook e gráficos nativos', ({ t, espera }) => {
    const ctx = carregar(criarContexto(), 'lib/xlsx.full.min.js', 'js/store.js', 'js/excel.js');
    const E = ctx.Estoque, X = ctx.ExcelExport;
    const st = E.demoState();
    const wb = X.buildWorkbook(st);
    const charts = wb._charts || [];

    t('gera as 8 abas esperadas', () => {
      espera.igual(wb.SheetNames.length, 8, 'abas');
      ['Dashboard', 'Produtos', 'Movimentacoes', 'Curva ABC', 'Compras', 'Categorias', 'Alertas', 'Instrucoes'].forEach((n) => {
        espera.ok(wb.SheetNames.includes(n), 'aba ' + n);
      });
    });

    t('plano de compras e colunas de planejamento no Excel', () => {
      const p = wb.Sheets.Produtos;
      espera.igual(p.Q4.v, 'Prazo (dias)', 'coluna Q');
      espera.igual(p.R4.v, 'Seguranca', 'coluna R');
      const c = wb.Sheets.Compras;
      espera.igual(c.A4.v, 'SKU', 'início da tabela');
      espera.igual(c.I4.v, 'Sugestao', 'coluna de sugestão');
      espera.igual(c.M4.v, 'Status', 'coluna de status');
      let linha = 0;
      for (let r = 5; r <= 40; r++) if (c['A' + r] && c['A' + r].v === 'ACX-001') { linha = r; break; }
      espera.ok(linha > 0, 'Cabo HDMI presente no plano');
      espera.igual(c['F' + linha].v, 7, 'prazo do fornecedor');
      espera.igual(c['G' + linha].v, 20, 'estoque de segurança');
      espera.igual(c['H' + linha].v, 100, 'ponto de pedido');
      espera.igual(c['I' + linha].v, 200, 'sugestão de compra');
      espera.igual(c['M' + linha].v, 'Ruptura', 'status');
    });

    t('gráficos apontam para planilhas e faixas existentes', () => {
      espera.igual(charts.length, 10, '10 gráficos nativos');
      espera.igual(charts.filter((c) => c.chart.type === 'doughnut').length, 1, 'um gráfico de rosca');
      const nomes = new Set(wb.SheetNames);
      charts.forEach((c) => {
        espera.ok(nomes.has(c.sheet), 'aba do gráfico: ' + c.sheet);
        const tipo = c.chart && c.chart.type;
        espera.ok(['bar', 'column', 'line', 'pie', 'doughnut'].includes(tipo), 'tipo válido: ' + tipo);
        espera.ok(Array.isArray(c.chart.series) && c.chart.series.length > 0, 'série presente');
      });
    });

    t('respeita a estrutura do SheetJS (ref, cols, autofiltro)', () => {
      const ws = wb.Sheets.Produtos;
      espera.ok(ws['!ref'] && /^A1:/.test(ws['!ref']), 'ref: ' + ws['!ref']);
      espera.ok(Array.isArray(ws['!cols']) && ws['!cols'].length > 3, 'larguras de coluna');
      espera.ok(/^[A-Z]+\d+:[A-Z]+\d+$/.test(ws['!autofilter'].ref), 'autofiltro válido: ' + ws['!autofilter'].ref);
      const comMerge = wb.SheetNames.filter((n) => (wb.Sheets[n]['!merges'] || []).length > 0);
      espera.ok(comMerge.length >= 1, 'títulos mesclados nas abas: ' + comMerge.join(', '));
    });

    t('prepareFiles descompacta o xlsx e injeta os gráficos', async () => {
      const c2 = carregar(criarContexto(), 'lib/xlsx.full.min.js', 'js/store.js', 'js/excel.js');
      const wb2 = c2.ExcelExport.buildWorkbook(c2.Estoque.demoState());
      const ch = wb2._charts || [];
      await c2.ExcelExport.prepareFiles(wb2);
      espera.ok(wb2.files['xl/workbook.xml'], 'workbook.xml');
      espera.ok(wb2.files['xl/worksheets/sheet1.xml'], 'sheet1.xml');
      delete wb2._charts;
      c2.ExcelExport.injectCharts(wb2, ch);
      const arquivos = Object.keys(wb2.files);
      const graficos = arquivos.filter((f) => /^xl\/charts\/chart[^/]+\.xml$/.test(f));
      espera.igual(graficos.length, ch.length, 'um xml por gráfico');
      const desenhos = arquivos.filter((f) => /^xl\/drawings\/drawing[^/]+\.xml$/.test(f));
      espera.ok(desenhos.length > 0, 'drawings criados');
      const tipos = wb2.files['[Content_Types].xml'] || '';
      espera.ok(tipos.includes('chart+xml'), 'content type de gráfico');
      espera.ok(!tipos.includes('@@'), 'sem placeholders');
      const rels = wb2.files['xl/worksheets/_rels/sheet1.xml.rels'] || '';
      espera.ok(/drawing/.test(rels), 'relacionamento do drawing');
      const sheet1 = wb2.files['xl/worksheets/sheet1.xml'];
      espera.ok(sheet1.includes('<drawing'), 'elemento drawing na planilha');
      const desenho1 = String(wb2.files['xl/drawings/drawing1.xml']);
      espera.ok(/<c:chart[^>]*r:id="rId\d+"/.test(desenho1), 'gráfico referencia rId simples');
      espera.ok(!desenho1.includes('rIdrId'), 'sem rId duplicado no drawing');
      espera.ok(/<xdr:cNvPr id="\d+"/.test(desenho1), 'identificador numérico no drawing');
      const rosca = arquivos.filter((f) => /^xl\/charts\/chart5_2\.xml$/.test(f))[0];
      const xmlRosca = rosca ? String(wb2.files[rosca]) : '';
      espera.ok(xmlRosca.includes('<c:doughnutChart>'), 'rosca usa doughnutChart');
      espera.ok(xmlRosca.includes('<c:holeSize val="55"/>'), 'furo da rosca');
      espera.ok(!xmlRosca.includes('<c:catAx>'), 'rosca sem eixos');
    });


    t('células ficam dentro da faixa declarada (sem ref gigante)', () => {
      wb.SheetNames.forEach((n) => {
        const ws = wb.Sheets[n];
        const fim = ctx.XLSX.utils.decode_range(ws['!ref']).e;
        espera.ok(fim.c < 20, n + ': coluna final ' + fim.c);
        const fora = Object.keys(ws).filter((k) => k[0] !== '!').filter((k) => {
          const c = ctx.XLSX.utils.decode_cell(k);
          return c.r > fim.r || c.c > fim.c;
        });
        espera.igual(fora.length, 0, n + ': células fora da faixa ' + fora.slice(0, 3).join(','));
      });
      espera.igual(wb.Sheets.Produtos.A4.v, 'SKU', 'cabeçalho na linha 4');
      espera.ok(wb.Sheets.Produtos.A5 && wb.Sheets.Produtos.A5.v, 'primeiro SKU na linha 5');
      espera.igual(wb.Sheets.Movimentacoes.A4.v, 'Data', 'cabeçalho da movimentação');
      espera.igual(wb.Sheets.Dashboard.O4.v, 'Entradas', 'dados do gráfico do painel');
      espera.ok(typeof wb.Sheets.Dashboard.A5.v === 'number', 'KPI numérico na linha 5');
    });

    t('arquivo final preserva os valores no round-trip', async () => {
      const c4 = carregar(criarContexto(), 'lib/xlsx.full.min.js', 'js/store.js', 'js/excel.js');
      const wb4 = c4.ExcelExport.buildWorkbook(c4.Estoque.demoState());
      const ch4 = wb4._charts || [];
      await c4.ExcelExport.prepareFiles(wb4);
      delete wb4._charts;
      c4.ExcelExport.injectCharts(wb4, ch4);
      const buf = await c4.ExcelExport.zipFiles(wb4.files);
      fs.mkdirSync(path.join(RAIZ, 'tests', '.out'), { recursive: true });
      fs.writeFileSync(path.join(RAIZ, 'tests', '.out', 'validacao.xlsx'), buf);
      const lido = ctx.XLSX.read(buf, { type: 'array' });
      espera.igual(lido.SheetNames.length, 8, 'abas relidas');
      const prod = lido.Sheets.Produtos;
      espera.igual(prod.B4.v, 'Produto', 'cabeçalho do produto');
      espera.igual(prod.A5.v, 'ACX-005', 'SKU da primeira linha');
      espera.igual(prod.G4.v, 'Estoque atual', 'coluna de saldo');
      const mov = lido.Sheets.Movimentacoes;
      espera.igual(mov.A4.v, 'Data', 'cabeçalho do histórico');
      espera.ok(String(mov.A5.v).startsWith('2026-'), 'data da primeira movimentação: ' + mov.A5.v);
      const dash = lido.Sheets.Dashboard;
      espera.igual(dash.A4.v, 'PRODUTOS ATIVOS', 'rótulo do KPI');
      espera.igual(dash.A5.v, 20, 'produtos no KPI');
      espera.igual(dash.B5.v, 1164, 'unidades no KPI');
    });

    t('foto do produto vira imagem nativa e content types completos', async () => {
      const c5 = carregar(criarContexto(), 'lib/xlsx.full.min.js', 'js/store.js', 'js/excel.js');
      const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
      const st5 = c5.Estoque.demoState();
      st5.produtos[0].nome = 'Produto com foto';
      st5.produtos[0].img = PNG;
      const wb5 = c5.ExcelExport.buildWorkbook(st5);
      espera.igual((wb5._images || []).length, 1, 'imagem registrada no workbook');
      espera.igual(wb5.Sheets.Produtos.P4.v, 'Foto', 'coluna Foto no cabeçalho');
      const ancora = wb5._images[0];
      espera.igual(ancora.col, 15, 'imagem ancorada na coluna P');
      espera.igual(wb5.Sheets.Produtos['B' + (ancora.row + 1)].v, 'Produto com foto', 'imagem ancorada na linha do produto');
      const ch5 = wb5._charts || [], ft5 = wb5._images || [];
      await c5.ExcelExport.prepareFiles(wb5);
      delete wb5._charts; delete wb5._images;
      c5.ExcelExport.injectCharts(wb5, ch5, ft5);
      const arquivos = Object.keys(wb5.files);
      const midias = arquivos.filter((n) => /^xl\/media\/foto\d+\.(png|jpg)$/.test(n));
      espera.igual(midias.length, 1, 'mídia da foto no pacote');
      const ehBytes = (x) => Object.prototype.toString.call(x) === '[object Uint8Array]';
      espera.ok(ehBytes(wb5.files[midias[0]]), 'mídia como bytes');
      espera.ok(wb5.files[midias[0]].length > 50, 'bytes da imagem preservados');
      const desenhoFile = arquivos.find((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n) && String(wb5.files[n]).includes('<xdr:pic>'));
      const desenho = desenhoFile ? String(wb5.files[desenhoFile]) : '';
      espera.ok(desenho.includes('<xdr:pic>'), 'elemento pic no drawing de Produtos');
      espera.ok(desenho.includes('<a:blip r:embed="'), 'blip com relacionamento');
      espera.ok(desenho.includes('descr="Produto com foto"'), 'texto alternativo com o nome');
      espera.ok(/r:embed="rId\d+"/.test(desenho), 'relacionamento rId válido');
      const rels = String(wb5.files['xl/drawings/_rels/' + desenhoFile.split('/').pop() + '.rels'] || '');
      espera.ok(rels.includes('relationships/image'), 'relacionamento de imagem');
      espera.ok(rels.includes('../media/foto1.png'), 'relacionamento aponta para a mídia');
      const ct = String(wb5.files['[Content_Types].xml']);
      const draws = arquivos.filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n));
      const charts = arquivos.filter((n) => /^xl\/charts\/chart[^/]+\.xml$/.test(n));
      espera.igual(draws.length, 5, 'cinco drawings');
      espera.igual(charts.length, ch5.length, 'um chart por gráfico');
      draws.concat(charts).forEach((n) => {
        espera.ok(ct.includes('<Override PartName="/' + n + '"'), 'content type com barra inicial: ' + n);
      });
      espera.ok(ct.includes('ContentType="image/png"'), 'default de PNG');
      const copia = await c5.ExcelExport.unzip(await c5.ExcelExport.zipFiles(wb5.files));
      const voltou = copia[midias[0]];
      espera.ok(ehBytes(voltou), 'mídia volta como bytes');
      espera.igual(voltou.length, wb5.files[midias[0]].length, 'mídia íntegra no zip');
      espera.igual(voltou[0], 0x89, 'assinatura PNG preservada');
    });

    t('zip final é legível e mantém todos os arquivos', async () => {
      const c3 = carregar(criarContexto(), 'lib/xlsx.full.min.js', 'js/store.js', 'js/excel.js');
      const wb3 = c3.ExcelExport.buildWorkbook(c3.Estoque.demoState());
      const ch = wb3._charts || [];
      await c3.ExcelExport.prepareFiles(wb3);
      delete wb3._charts;
      c3.ExcelExport.injectCharts(wb3, ch);
      const bytes = await c3.ExcelExport.zipFiles(wb3.files);
      espera.igual(bytes[0], 0x50, 'assinatura PK');
      espera.igual(bytes[1], 0x4b, 'assinatura PK 2');
      espera.ok(bytes.length > 20000, 'arquivo com conteúdo: ' + bytes.length + ' bytes');
      const devolta = await c3.ExcelExport.unzip(bytes);
      espera.igual(Object.keys(devolta).length, Object.keys(wb3.files).length, 'mesma quantidade de entradas');
      espera.ok(String(devolta['xl/workbook.xml']).includes('<workbook'), 'workbook íntegro');
      const chartsNoZip = Object.keys(devolta).filter((f) => /^xl\/charts\/chart[^/]+\.xml$/.test(f));
      espera.igual(chartsNoZip.length, ch.length, 'gráficos preservados');
      const problemas = await auditarZip(bytes, wb3.files);
      espera.igual(problemas.length, 0, 'zip auditado: ' + problemas.slice(0, 3).join(' | '));
    });
  }),
];