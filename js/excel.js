/* ============================================================
   excel.js — Geracao da planilha (SheetJS) com graficos nativos
   ============================================================ */
(function (global) {
  'use strict';
  const E = global.Estoque;

  /* ---------- cores ---------- */
  const C = {
    ink: '1F2A37', brand: '1B7F63', brandDark: '11543F', brandSoft: 'EAF5F1',
    gray: 'F3F4F6', muted: '6B7280',
    ok: 'E7F6EC', baixo: 'FFF6DA', zerado: 'FDE8EA', white: 'FFFFFF', amber: 'E7A100', red: 'D64545',
  };
  const ARGB = (c) => 'FF' + c;
  const PALETTE = ['1B7F63', '2F80ED', 'E7A100', '9B51E0', '26A69A', 'EF6C00', '5C6BC0', 'C2185B', '7CB342', '00838F'].
    map((c) => 'FF' + c);

  /* ---------- estilo de celula ---------- */
  function S(o) {
    o = o || {};
    const s = {};
    if (o.bold || o.size || o.color || o.italic) {
      s.font = { name: 'Calibri', sz: o.size || 11, bold: !!o.bold, italic: !!o.italic };
      if (o.color) s.font.color = { rgb: ARGB(o.color) };
    }
    if (o.fill) {
      s.fill = { patternType: 'solid', fgColor: { rgb: ARGB(o.fill) } };
    }
    if (o.border) {
      const b = { style: o.border };
      s.border = { top: b, bottom: b, left: b, right: b };
    }
    if (o.align || o.wrap || o.valign) s.alignment = { horizontal: o.align || 'left', vertical: o.valign || 'center', wrapText: !!o.wrap };
    if (o.numFmt) s.numFmt = o.numFmt;
    return s;
  }
  const FMT = {
    money: '"R$" #,##0.00',
    money0: '"R$" #,##0',
    int: '#,##0',
    pct: '0.0%',
    pctSimple: '0%',
    date: 'dd/mm/yyyy',
  };

  /* ---------- construtor de aba ---------- */
  // Aceita tanto a celula completa ('B7') quanto a coluna + linha ('B', 7).
  function endereco(c, r) {
    const s = String(c);
    return /[0-9]$/.test(s) ? s : s + r;
  }

  function sheetBuilder(name) {
    const ws = {};
    const styles = {};
    let maxR = 0, maxC = 0, lead = 0;
    const b = {
      ws, styles, name,
      offset(n) { lead = n; return b; },
      set(c, r, v, style) {
        const o = v === undefined || v === null ? '' : v;
        const a = endereco(c, r);
        ws[a] = { t: typeof o === 'number' ? 'n' : (typeof o === 'boolean' ? 'b' : 's'), v: o };
        if (style) styles[a] = style;
        maxR = Math.max(maxR, XLSX.utils.decode_cell(a).r + 1);
        maxC = Math.max(maxC, XLSX.utils.decode_col(String(c).replace(/\d+/g, '')) + 1);
        return b;
      },
      formula(c, r, f, style) {
        const a = endereco(c, r);
        ws[a] = { t: 'n', f };
        if (style) styles[a] = style;
        maxR = Math.max(maxR, XLSX.utils.decode_cell(a).r + 1);
        maxC = Math.max(maxC, XLSX.utils.decode_col(String(c).replace(/\d+/g, '')) + 1);
        return b;
      },
      row(r, values, style) {
        values.forEach((v, i) => { if (v !== undefined) b.set(XLSX.utils.encode_col(lead + i) + r, r, v, style); });
        return b;
      },
      merge(start, end) {
        (ws['!merges'] = ws['!merges'] || []).push({ s: XLSX.utils.decode_cell(start), e: XLSX.utils.decode_cell(end) });
        return b;
      },
      rowHeight(r, h) { (b._hs = b._hs || {})[r] = h; return b; },
      widths(arr) { b._w = arr; return b; },
      autofilter(ref) { b._af = ref; return b; },
      done() {
        if (b._w && b._w.length) ws['!cols'] = b._w.map((x) => ({ wch: x }));
        if (b._hs) { ws['!rows'] = []; Object.keys(b._hs).forEach((r) => { ws['!rows'][+r - 1] = { hpt: b._hs[r] }; }); }
        Object.keys(styles).forEach((k) => { ws[k].s = styles[k]; });
        ws['!ref'] = XLSX.utils.encode_range({ s: { c: 0, r: 0 }, e: { c: Math.max(maxC, 1) - 1, r: Math.max(maxR, 1) - 1 } });
        if (b._af) ws['!autofilter'] = { ref: b._af };
        return ws;
      },
    };
    return b;
  }
  const q = (i) => XLSX.utils.encode_col(i);

  function titleBlock(b, titulo, subtitulo) {
    b.set('A1', 1, titulo, S({ bold: true, size: 18, color: C.brandDark }));
    b.rowHeight(1, 30);
    if (subtitulo) b.set('A2', 2, subtitulo, S({ size: 10, color: C.muted, italic: true }));
  }
  function headerRow(b, r, headers, opts) {
    opts = opts || {};
    headers.forEach((h, i) => {
      b.set(q(i) + r, r, h, S({ bold: true, color: C.white, fill: opts.fill || C.brand, align: opts.align || 'left', border: 'thin', wrap: true }));
    });
    b.rowHeight(r, opts.height || 26);
  }
  const STATUS_LABEL = { ok: 'OK', baixo: 'Baixo', zerado: 'Zerado' };
  function statusStyle(st) {
    if (st === 'zerado') return S({ fill: C.zerado, color: C.red, bold: true, border: 'hair', align: 'center' });
    if (st === 'baixo') return S({ fill: C.baixo, color: '8A5A00', bold: true, border: 'hair', align: 'center' });
    return S({ fill: C.ok, color: C.brandDark, border: 'hair', align: 'center' });
  }
  const HAIR = S({ border: 'hair' });


  /* ---------- graficos nativos do Excel (DrawingML) ---------- */
  const COL_W_PX = 64, ROW_H_PX = 20;
  const TXPR = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="6B7280"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="pt-BR"/></a:p></c:txPr>';

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function seriesXml(s, i, isBar) {
    const col = s.color ? 'FF' + s.color : PALETTE[i % PALETTE.length];
    const n = s.values.length;
    let x = '<c:ser><c:idx val="' + i + '"/><c:order val="' + i + '"/>';
    x += '<c:tx><c:strRef><c:f>' + esc(s.nameRef) + '</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>' + esc(s.name) + '</c:v></c:pt></c:strCache></c:strRef></c:tx>';
    if (isBar) {
      x += '<c:spPr><a:solidFill><a:srgbClr val="' + col + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>';
      x += '<c:invertIfNegative val="0"/>';
    } else {
      x += '<c:spPr><a:ln w="28000" cap="rnd"><a:solidFill><a:srgbClr val="' + col + '"/></a:solidFill><a:round/></a:ln></c:spPr>';
      x += '<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="' + col + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>';
    }
    x += '<c:cat><c:strRef><c:f>' + esc(s.catRef) + '</c:f><c:strCache><c:ptCount val="' + n + '"/>';
    s.labels.forEach((l, k) => { x += '<c:pt idx="' + k + '"><c:v>' + esc(l) + '</c:v></c:pt>'; });
    x += '</c:strCache></c:strRef></c:cat>';
    x += '<c:val><c:numRef><c:f>' + esc(s.ref) + '</c:f><c:numCache><c:formatCode>' + esc(s.fmt || 'General') + '</c:formatCode><c:ptCount val="' + n + '"/>';
    s.values.forEach((v, k) => { x += '<c:pt idx="' + k + '"><c:v>' + (isFinite(v) ? v : 0) + '</c:v></c:pt>'; });
    x += '</c:numCache></c:numRef></c:val></c:ser>';
    return x;
  }

  function pieSeriesXml(s, i) {
    const n = s.values.length;
    let x = '<c:ser><c:idx val="' + i + '"/><c:order val="' + i + '"/>';
    x += '<c:tx><c:strRef><c:f>' + esc(s.nameRef) + '</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>' + esc(s.name) + '</c:v></c:pt></c:strCache></c:strRef></c:tx>';
    const cores = s.colors || ['1B7F63', '2F80ED', 'E7A100', '9B51E0', 'EB5757', '00A3A3', 'F2994A'];
    for (let k = 0; k < n; k++) {
      x += '<c:dPt><c:idx val="' + k + '"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="' + cores[k % cores.length] + '"/></a:solidFill>' +
        '<a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>';
    }
    x += '<c:dLbls><c:numFmt formatCode="0.0%" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + TXPR +
      '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/></c:dLbls>';
    x += '<c:cat><c:strRef><c:f>' + esc(s.catRef) + '</c:f><c:strCache><c:ptCount val="' + n + '"/>';
    s.labels.forEach((l, k) => { x += '<c:pt idx="' + k + '"><c:v>' + esc(l) + '</c:v></c:pt>'; });
    x += '</c:strCache></c:strRef></c:cat>';
    x += '<c:val><c:numRef><c:f>' + esc(s.ref) + '</c:f><c:numCache><c:formatCode>' + esc(s.fmt || 'General') + '</c:formatCode><c:ptCount val="' + n + '"/>';
    s.values.forEach((v, k) => { x += '<c:pt idx="' + k + '"><c:v>' + (isFinite(v) ? v : 0) + '</c:v></c:pt>'; });
    x += '</c:numCache></c:numRef></c:val></c:ser>';
    return x;
  }

  function axisXml(id1, id2, kind, o) {
    // Ordem dos elementos segue o schema CT_CatAx/CT_ValAx do ECMA-376.
    const catAx = '<c:catAx><c:axId val="' + id1 + '"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="' + (kind === 'bar' ? 'l' : 'b') + '"/>' +
      (kind === 'bar' ? '<c:majorGridlines/>' : '') +
      '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
      TXPR +
      '<c:crossAx val="' + id2 + '"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>' +
      (kind === 'line' ? '<c:tickLblSkip val="' + (o.catSkip || 1) + '"/>' : '') +
      '<c:noMultiLvlLbl val="0"/></c:catAx>';
    const valAx = '<c:valAx><c:axId val="' + id2 + '"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="' + (kind === 'bar' ? 'b' : 'l') + '"/>' +
      '<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E5E7EB"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' +
      '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" b="0"><a:solidFill><a:srgbClr val="6B7280"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="pt-BR" sz="900"/><a:t>' + esc(o.valueTitle || 'Valor') + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>' +
      '<c:numFmt formatCode="' + esc(o.numFmt || 'General') + '" sourceLinked="0"/>' +
      '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
      TXPR +
      '<c:crossAx val="' + id1 + '"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>';
    return { catAx, valAx };
  }

  function chartXml(o) {
    const kind = o.type || 'column';
    const isBar = (kind === 'bar' || kind === 'column');
    const isPie = (kind === 'pie' || kind === 'doughnut');
    const sers = o.series.map((s, i) => isPie ? pieSeriesXml(s, i) : seriesXml(s, i, isBar)).join('');
    const ax = axisXml('5001001', '5001002', kind, o);
    let plot;
    if (isPie) {
      plot = '<c:' + (kind === 'doughnut' ? 'doughnutChart' : 'pieChart') + '><c:varyColors val="1"/>' + sers +
        '<c:firstSliceAng val="0"/>' + (kind === 'doughnut' ? '<c:holeSize val="55"/>' : '') + '</c:' + (kind === 'doughnut' ? 'doughnutChart' : 'pieChart') + '>';
    } else if (kind === 'bar' || kind === 'column') {
      plot = '<c:barChart><c:barDir val="' + (kind === 'bar' ? 'bar' : 'col') + '"/><c:grouping val="' + (o.stacked ? 'stacked' : 'clustered') + '"/><c:varyColors val="0"/>' + sers +
        '<c:gapWidth val="' + (o.gap || 60) + '"/><c:overlap val="' + (o.stacked ? 100 : (o.series.length > 1 ? -10 : 0)) + '"/>' +
        '<c:axId val="5001001"/><c:axId val="5001002"/></c:barChart>';
    } else {
      plot = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' + sers + '<c:marker val="1"/><c:smooth val="0"/>' +
        '<c:axId val="5001001"/><c:axId val="5001002"/></c:lineChart>';
    }
    const legend = o.legend === null || o.legend === false ? '' :
      '<c:legend><c:legendPos val="' + (o.legend || 'b') + '"/><c:overlay val="0"/>' + TXPR + '</c:legend>';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<c:roundedCorners val="0"/><c:chart>' +
      '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200" b="1"><a:solidFill><a:srgbClr val="1F2A37"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="pt-BR" sz="1200" b="1"/><a:t>' + esc(o.title) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>' +
      '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>' + plot + (isPie ? '' : ax.catAx + ax.valAx) +
      '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>' +
      legend +
      '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
      '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="E5E7EB"/></a:solidFill></a:ln></c:spPr>' +
      '</c:chartSpace>';
  }

  function anchorXml(rid, id, from, wPx, hPx) {
    const offX = 8, offY = 8;
    const to = { col: from.col + Math.floor((offX + wPx) / COL_W_PX), row: from.row + Math.floor((offY + hPx) / ROW_H_PX) };
    return '<xdr:twoCellAnchor editAs="oneCell">' +
      '<xdr:from><xdr:col>' + from.col + '</xdr:col><xdr:colOff>' + (offX * 9525) + '</xdr:colOff><xdr:row>' + from.row + '</xdr:row><xdr:rowOff>' + (offY * 9525) + '</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>' + to.col + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + to.row + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + id + '" name="Grafico ' + id + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="' + rid + '"/>' +
      '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>';
  }

  function valoresCol(ws, c, r0, r1) {
    const out = [];
    for (let i = r0; i <= r1; i++) {
      const cell = ws[q(c) + i];
      out.push(cell && typeof cell.v === 'number' ? cell.v : 0);
    }
    return out;
  }

  /* ---------- helpers de dados ---------- */
  function corte(s, n) {
    s = String(s || '');
    return s.length > n ? s.slice(0, n - 1) + '…' : s;
  }
  function diasAtras(iso) {
    if (!iso) return 1e9;
    const d = new Date(iso + 'T00:00:00');
    const h = new Date(); h.setHours(0, 0, 0, 0);
    return Math.round((h - d) / 86400000);
  }
  function ultimosDias(n) {
    const out = [];
    const h = new Date();
    for (let d = n - 1; d >= 0; d--) {
      const dt = new Date(h); dt.setDate(h.getDate() - d);
      const iso = dt.getFullYear() + '-' + String(dt.getMonth() + 1).padStart(2, '0') + '-' + String(dt.getDate()).padStart(2, '0');
      out.push({ iso, label: String(dt.getDate()).padStart(2, '0') + '/' + String(dt.getMonth() + 1).padStart(2, '0') });
    }
    return out;
  }
  function vendasPorCategoria(movs, cat) {
    const catDe = new Map(cat.map((p) => [p.id, p.categoria]));
    const m = new Map();
    for (const x of movs) {
      if (x.tipo !== E.MOV.SAIDA || diasAtras(x.data) > 90) continue;
      const c = catDe.get(x.produtoId) || 'Geral';
      m.set(c, (m.get(c) || 0) + x.qtd * (x.preco || 0));
    }
    return [...m.entries()].map(([categoria, valor]) => ({ categoria, valor: E.round2(valor) })).sort((a, b) => b.valor - a.valor);
  }
  function resumoMensal(movs) {
    const m = new Map();
    const nomes = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
    for (let i = 5; i >= 0; i--) {
      const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - i);
      const k = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
      m.set(k, { label: nomes[d.getMonth()] + '/' + String(d.getFullYear()).slice(2), entradas: 0, saidas: 0, receita: 0 });
    }
    for (const x of movs) {
      const o = m.get((x.data || '').slice(0, 7));
      if (!o) continue;
      if (x.tipo === E.MOV.ENTRADA) o.entradas += x.qtd;
      else if (x.tipo === E.MOV.SAIDA) { o.saidas += x.qtd; o.receita += x.qtd * (x.preco || 0); }
      else o.entradas += x.qtd;
    }
    return [...m.values()].map((o) => { o.receita = E.round2(o.receita); return o; });
  }
  function agregarCategorias(cat) {
    const m = new Map();
    for (const p of cat) {
      const o = m.get(p.categoria) || { categoria: p.categoria, produtos: 0, unidades: 0, custo: 0, venda: 0 };
      o.produtos++; o.unidades += Math.max(0, p.saldo); o.custo += p.valorCusto; o.venda += p.valorVenda;
      m.set(p.categoria, o);
    }
    return [...m.values()].map((o) => ({ categoria: o.categoria, produtos: o.produtos, unidades: E.round3(o.unidades), custo: E.round2(o.custo), venda: E.round2(o.venda) })).sort((a, b) => b.custo - a.custo);
  }


  /* ---------- montagem do workbook ---------- */
  function buildWorkbook(state) {
    const cat = E.catalogo(state);
    const prods = [...cat].sort((a, b) => (a.categoria + a.nome).localeCompare(b.categoria + b.nome, 'pt-BR'));
    const movs = [...state.movimentacoes].sort((a, b) => (b.data + b.id).localeCompare(a.data + a.id));
    const prodById = new Map(state.produtos.map((p) => [p.id, p]));
    const wb = XLSX.utils.book_new();
    const charts = [];
    const stamp = E.nowStamp();
    const empresa = state.config.empresa || 'Minha Empresa';
    const totalItens = cat.length;
    const unidades = E.round3(cat.reduce((a, p) => a + Math.max(0, p.saldo), 0));
    const valorCusto = E.round2(cat.reduce((a, p) => a + p.valorCusto, 0));
    const valorVenda = E.round2(cat.reduce((a, p) => a + p.valorVenda, 0));
    const alertas = cat.filter((p) => p.status !== 'ok');
    const vendas30 = movs.filter((m) => m.tipo === E.MOV.SAIDA && diasAtras(m.data) <= 30);
    const receita30 = vendas30.reduce((a, m) => a + m.qtd * (m.preco || 0), 0);

    /* ===== DASHBOARD ===== */
    const db = sheetBuilder('Dashboard');
    db.set('A1', 1, empresa, S({ bold: true, size: 22, color: C.brandDark }));
    db.set('A2', 2, 'Controle de Estoque · Painel Gerencial · atualizado em ' + stamp, S({ size: 10, color: C.muted }));
    db.rowHeight(1, 34);
    const kpis = [
      ['PRODUTOS ATIVOS', totalItens, FMT.int, C.brand],
      ['UNIDADES EM ESTOQUE', unidades, FMT.int, '2F80ED'],
      ['VALOR DO ESTOQUE (CUSTO)', valorCusto, FMT.money0, C.brandDark],
      ['VALOR DE VENDA POTENCIAL', valorVenda, FMT.money0, '9B51E0'],
      ['PRODUTOS EM ALERTA', alertas.length, FMT.int, alertas.length ? C.red : C.brand],
      ['RECEITA (ULTIMOS 30 DIAS)', E.round2(receita30), FMT.money0, C.amber],
    ];
    kpis.forEach((k, i) => {
      const c = q(i);
      db.set(c + '4', 4, k[0], S({ size: 9, bold: true, color: C.muted, fill: C.gray }));
      db.set(c + '5', 5, k[1], S({ size: 16, bold: true, color: k[3], fill: C.gray, numFmt: k[2] }));
      db.rowHeight(5, 30);
    });
    db.widths([22, 20, 24, 24, 20, 22, 14, 14, 14, 14, 14, 14]);

    const DD = 13; // coluna N: area de dados dos graficos
    db.set(q(DD) + 1, 1, 'DADOS DOS GRAFICOS', S({ bold: true, size: 9, color: 'AAAAAA' }));
    // 1) Movimentacoes por dia
    let r = 3;
    db.set(q(DD) + r, r, 'Movimentacoes por dia (30 dias)', S({ bold: true })); r++;
    const hDia = r;
    db.set(q(DD) + r, r, 'Data', S({ bold: true, color: C.white, fill: C.brandDark }));
    db.set(q(DD + 1) + r, r, 'Entradas', S({ bold: true, color: C.white, fill: C.brand }));
    db.set(q(DD + 2) + r, r, 'Saidas', S({ bold: true, color: C.white, fill: '2F80ED' }));
    const dias = ultimosDias(30);
    const diaStart = hDia + 1;
    dias.forEach((d, k) => {
      const rr = diaStart + k;
      db.set(q(DD) + rr, rr, d.iso, S({ numFmt: FMT.date, align: 'center' }));
      db.set(q(DD + 1) + rr, rr, 0, S({ numFmt: FMT.int }));
      db.set(q(DD + 2) + rr, rr, 0, S({ numFmt: FMT.int }));
    });
    const diaEnd = diaStart + dias.length - 1;
    const idxDia = new Map(dias.map((d, k) => [d.iso, diaStart + k]));
    for (const m of movs) {
      const rr = idxDia.get(m.data);
      if (!rr) continue;
      const cc = q(m.tipo === E.MOV.SAIDA ? DD + 2 : DD + 1) + rr;
      if (db.ws[cc]) db.ws[cc].v = (db.ws[cc].v || 0) + m.qtd;
    }

    // 2) Vendas por categoria
    const vendasCat = vendasPorCategoria(movs, cat);
    r = diaEnd + 3;
    db.set(q(DD) + r, r, 'Receita de vendas por categoria (90 dias)', S({ bold: true })); r++;
    const hCat = r;
    db.set(q(DD) + r, r, 'Categoria', S({ bold: true, color: C.white, fill: C.brandDark }));
    db.set(q(DD + 1) + r, r, 'Receita', S({ bold: true, color: C.white, fill: C.brandDark }));
    const vcStart = hCat + 1;
    vendasCat.forEach((v, k) => {
      db.set(q(DD) + (vcStart + k), vcStart + k, v.categoria, S({}));
      db.set(q(DD + 1) + (vcStart + k), vcStart + k, v.valor, S({ numFmt: FMT.money }));
    });
    const vcEnd = vcStart + Math.max(vendasCat.length, 1) - 1;

    // 3) Situacao do estoque
    r = vcEnd + 3;
    db.set(q(DD) + r, r, 'Situacao do estoque', S({ bold: true })); r++;
    const hSit = r;
    db.set(q(DD) + r, r, 'Situacao', S({ bold: true, color: C.white, fill: C.brandDark }));
    db.set(q(DD + 1) + r, r, 'Produtos', S({ bold: true, color: C.white, fill: C.brandDark }));
    const sv = [
      ['Adequado', cat.filter((p) => p.status === 'ok').length],
      ['Estoque baixo', cat.filter((p) => p.status === 'baixo').length],
      ['Zerado', cat.filter((p) => p.status === 'zerado').length],
    ];
    const sitStart = hSit + 1;
    sv.forEach((v, k) => {
      db.set(q(DD) + (sitStart + k), sitStart + k, v[0], S({}));
      db.set(q(DD + 1) + (sitStart + k), sitStart + k, v[1], S({ numFmt: FMT.int }));
    });
    const sitEnd = sitStart + 2;

    // 4) Top 10 por capital
    const top = [...cat].sort((a, b) => b.valorCusto - a.valorCusto).slice(0, 10);
    r = sitEnd + 3;
    db.set(q(DD) + r, r, 'Top 10 por valor em estoque', S({ bold: true })); r++;
    const hTop = r;
    db.set(q(DD) + r, r, 'Produto', S({ bold: true, color: C.white, fill: C.brandDark }));
    db.set(q(DD + 1) + r, r, 'Valor (custo)', S({ bold: true, color: C.white, fill: C.brandDark }));
    const topStart = hTop + 1;
    top.forEach((p, k) => {
      db.set(q(DD) + (topStart + k), topStart + k, corte(p.nome, 26), S({}));
      db.set(q(DD + 1) + (topStart + k), topStart + k, p.valorCusto, S({ numFmt: FMT.money }));
    });
    const topEnd = topStart + Math.max(top.length, 1) - 1;

    const diasLabels = dias.map((d) => d.label);
    charts.push({ sheet: 'Dashboard', from: { col: 0, row: 6 }, w: 760, h: 340, chart: {
      type: 'column', title: 'Entradas x Saidas — ultimos 30 dias', legend: 'b', valueTitle: 'Unidades', gap: 40,
      catRef: 'Dashboard!$' + q(DD) + '$' + diaStart + ':$' + q(DD) + '$' + diaEnd,
      series: [
        { name: 'Entradas', ref: 'Dashboard!$' + q(DD + 1) + '$' + diaStart + ':$' + q(DD + 1) + '$' + diaEnd, nameRef: 'Dashboard!$' + q(DD + 1) + '$' + hDia, color: C.brand, values: valoresCol(db.ws, DD + 1, diaStart, diaEnd), labels: diasLabels },
        { name: 'Saidas', ref: 'Dashboard!$' + q(DD + 2) + '$' + diaStart + ':$' + q(DD + 2) + '$' + diaEnd, nameRef: 'Dashboard!$' + q(DD + 2) + '$' + hDia, color: '2F80ED', values: valoresCol(db.ws, DD + 2, diaStart, diaEnd), labels: diasLabels },
      ],
    }});
    charts.push({ sheet: 'Dashboard', from: { col: 0, row: 24 }, w: 460, h: 300, chart: {
      type: 'bar', title: 'Receita de vendas por categoria', legend: null, valueTitle: 'Receita', numFmt: FMT.money, gap: 55,
      catRef: 'Dashboard!$' + q(DD) + '$' + vcStart + ':$' + q(DD) + '$' + vcEnd,
      series: [{ name: 'Receita', ref: 'Dashboard!$' + q(DD + 1) + '$' + vcStart + ':$' + q(DD + 1) + '$' + vcEnd, nameRef: 'Dashboard!$' + q(DD + 1) + '$' + hCat, color: C.brand, fmt: FMT.money, values: valoresCol(db.ws, DD + 1, vcStart, vcEnd), labels: vendasCat.length ? vendasCat.map((v) => v.categoria) : ['Sem vendas'] }],
    }});
    charts.push({ sheet: 'Dashboard', from: { col: 5, row: 24 }, w: 420, h: 300, chart: {
      type: 'column', title: 'Situacao do estoque', legend: 'b', valueTitle: 'Produtos',
      catRef: 'Dashboard!$' + q(DD) + '$' + sitStart + ':$' + q(DD) + '$' + sitEnd,
      series: [{ name: 'Produtos', ref: 'Dashboard!$' + q(DD + 1) + '$' + sitStart + ':$' + q(DD + 1) + '$' + sitEnd, nameRef: 'Dashboard!$' + q(DD + 1) + '$' + hSit, color: C.amber, values: valoresCol(db.ws, DD + 1, sitStart, sitEnd), labels: sv.map((v) => v[0]) }],
    }});
    charts.push({ sheet: 'Dashboard', from: { col: 0, row: 41 }, w: 880, h: 340, chart: {
      type: 'bar', title: 'Top 10 produtos por capital em estoque', legend: null, valueTitle: 'Valor', numFmt: FMT.money, gap: 45,
      catRef: 'Dashboard!$' + q(DD) + '$' + topStart + ':$' + q(DD) + '$' + topEnd,
      series: [{ name: 'Valor em custo', ref: 'Dashboard!$' + q(DD + 1) + '$' + topStart + ':$' + q(DD + 1) + '$' + topEnd, nameRef: 'Dashboard!$' + q(DD + 1) + '$' + hTop, color: '9B51E0', fmt: FMT.money, values: valoresCol(db.ws, DD + 1, topStart, topEnd), labels: top.length ? top.map((p) => corte(p.nome, 26)) : ['Sem produtos'] }],
    }});
    XLSX.utils.book_append_sheet(wb, db.done(), 'Dashboard');

    /* ===== PRODUTOS ===== */
    const pb = sheetBuilder('Produtos');
    titleBlock(pb, 'Cadastro de Produtos', 'Uma linha por produto. O saldo e a soma das entradas menos as saidas da aba Movimentacoes. Prazo e seguranca alimentam a aba Compras. Nao altere a coluna ID (O).');
    headerRow(pb, 4, ['SKU', 'Produto', 'Categoria', 'Unidade', 'Custo unit.', 'Preco de venda', 'Estoque atual', 'Estoque minimo', 'Fornecedor', 'Status', 'Valor em custo', 'Valor em venda', 'Ultima mov.', 'Codigo de barras', 'ID', 'Foto', 'Prazo (dias)', 'Seguranca']);
    const imagens = [];
    prods.forEach((p, i) => {
      const rr = 5 + i;
      const zebra = i % 2 ? S({ border: 'hair', fill: 'FAFBFC' }) : S({ border: 'hair' });
      pb.set('A' + rr, rr, p.sku, S({ border: 'hair' }));
      pb.set('B' + rr, rr, p.nome, zebra);
      pb.set('C' + rr, rr, p.categoria, zebra);
      pb.set('D' + rr, rr, p.unidade, S({ border: 'hair', align: 'center' }));
      pb.set('E' + rr, rr, p.custo, S({ border: 'hair', numFmt: FMT.money }));
      pb.set('F' + rr, rr, p.preco, S({ border: 'hair', numFmt: FMT.money }));
      pb.set('G' + rr, rr, p.saldo, S({ border: 'hair', numFmt: FMT.int, bold: true }));
      pb.set('H' + rr, rr, p.minimo, S({ border: 'hair', numFmt: FMT.int }));
      pb.set('I' + rr, rr, p.fornecedor, zebra);
      pb.set('J' + rr, rr, STATUS_LABEL[p.status], statusStyle(p.status));
      pb.set('K' + rr, rr, p.valorCusto, S({ border: 'hair', numFmt: FMT.money }));
      pb.set('L' + rr, rr, p.valorVenda, S({ border: 'hair', numFmt: FMT.money }));
      pb.set('M' + rr, rr, p.ultimaMov, S({ border: 'hair', numFmt: FMT.date, align: 'center' }));
      pb.set('N' + rr, rr, p.codBarras || '', zebra);
      pb.set('O' + rr, rr, p.id, S({ color: 'BBBBBB', size: 8, border: 'hair' }));
      pb.set('P' + rr, rr, '', S({ border: 'hair' }));
      pb.set('Q' + rr, rr, p.leadTime, S({ border: 'hair', numFmt: FMT.int, align: 'center' }));
      pb.set('R' + rr, rr, p.seguranca, S({ border: 'hair', numFmt: FMT.int }));
      if (p.img) {
        pb.rowHeight(rr, 30);
        imagens.push({ sheet: 'Produtos', row: rr - 1, col: 15, dataUrl: p.img, nome: p.nome });
      }
    });
    const pEnd = prods.length + 4;
    const totRow = pEnd + 2;
    pb.formula('A', totRow, 'COUNTA(B5:B' + pEnd + ')', S({ bold: true, fill: C.gray, numFmt: FMT.int }));
    pb.set('E' + totRow, totRow, 'TOTAL', S({ bold: true, fill: C.gray, align: 'right' }));
    pb.formula('F', totRow, 'SUM(F5:F' + pEnd + ')', S({ bold: true, fill: C.gray, numFmt: FMT.money }));
    pb.formula('G', totRow, 'SUM(G5:G' + pEnd + ')', S({ bold: true, fill: C.gray, numFmt: FMT.int }));
    pb.formula('J', totRow, 'COUNTIF(J5:J' + pEnd + ',"Baixo")+COUNTIF(J5:J' + pEnd + ',"Zerado")', S({ bold: true, fill: C.gray, numFmt: FMT.int }));
    pb.formula('K', totRow, 'SUM(K5:K' + pEnd + ')', S({ bold: true, fill: C.gray, numFmt: FMT.money }));
    pb.formula('L', totRow, 'SUM(L5:L' + pEnd + ')', S({ bold: true, fill: C.gray, numFmt: FMT.money }));
    pb.autofilter('A4:R' + pEnd);
    pb.widths([12, 36, 16, 9, 13, 15, 13, 13, 18, 11, 14, 15, 12, 18, 14, 9, 11, 12]);
    const top12 = [...prods].sort((a, b) => b.valorCusto - a.valorCusto).slice(0, 12);
    const gRow = totRow + 4;
    pb.set('A' + gRow, gRow, 'Auxiliar do grafico — nao apague', S({ size: 9, italic: true, color: 'AAAAAA' }));
    pb.set('B' + gRow, gRow, 'Valor em custo', S({ size: 9, italic: true, color: 'AAAAAA' }));
    top12.forEach((p, k) => {
      pb.set('A' + (gRow + 2 + k), gRow + 2 + k, corte(p.nome, 24), S({}));
      pb.set('B' + (gRow + 2 + k), gRow + 2 + k, p.valorCusto, S({ numFmt: FMT.money }));
    });
    const gS = gRow + 2, gE = gS + Math.max(top12.length, 1) - 1;
    charts.push({ sheet: 'Produtos', from: { col: 0, row: totRow + 1 }, w: 800, h: 380, chart: {
      type: 'bar', title: 'Capital imobilizado — top 12 produtos', legend: null, valueTitle: 'Valor em custo', numFmt: FMT.money, gap: 40,
      catRef: 'Produtos!$A$' + gS + ':$A$' + gE,
      series: [{ name: 'Valor em custo', ref: 'Produtos!$B$' + gS + ':$B$' + gE, nameRef: 'Produtos!$B$' + gRow, color: C.brand, fmt: FMT.money, values: top12.map((p) => p.valorCusto), labels: top12.length ? top12.map((p) => corte(p.nome, 24)) : ['Sem produtos'] }],
    }});
    XLSX.utils.book_append_sheet(wb, pb.done(), 'Produtos');

    /* ===== MOVIMENTACOES ===== */
    const mb = sheetBuilder('Movimentacoes');
    titleBlock(mb, 'Movimentacoes', 'Cada linha e um movimento: Entrada (+) compra/devolucao, Saida (-) venda/consumo, Ajuste (contagem). ID produto corresponde a coluna O da aba Produtos.');
    headerRow(mb, 4, ['Data', 'Tipo', 'SKU', 'Produto', 'Categoria', 'Qtd', 'Custo unit.', 'Preco unit.', 'Motivo', 'Documento', 'Observacao', 'ID produto']);
    movs.forEach((m, i) => {
      const rr = 5 + i;
      const p = prodById.get(m.produtoId) || {};
      const tcol = m.tipo === E.MOV.ENTRADA ? C.brand : m.tipo === E.MOV.SAIDA ? '2F80ED' : C.amber;
      mb.set('A' + rr, rr, m.data, S({ border: 'hair', numFmt: FMT.date, align: 'center' }));
      mb.set('B' + rr, rr, E.MOV_LABEL[m.tipo], S({ border: 'hair', color: tcol, bold: true, align: 'center' }));
      mb.set('C' + rr, rr, p.sku || '', HAIR);
      mb.set('D' + rr, rr, p.nome || '', HAIR);
      mb.set('E' + rr, rr, p.categoria || '', HAIR);
      mb.set('F' + rr, rr, m.qtd, S({ border: 'hair', numFmt: FMT.int }));
      mb.set('G' + rr, rr, m.custo, S({ border: 'hair', numFmt: FMT.money }));
      mb.set('H' + rr, rr, m.preco, S({ border: 'hair', numFmt: FMT.money }));
      mb.set('I' + rr, rr, m.motivo, HAIR);
      mb.set('J' + rr, rr, m.doc, HAIR);
      mb.set('K' + rr, rr, m.obs, HAIR);
      mb.set('L' + rr, rr, m.produtoId, S({ color: 'BBBBBB', size: 8, border: 'hair' }));
    });
    const mEnd = movs.length + 4;
    mb.autofilter('A4:L' + mEnd);
    mb.widths([12, 11, 12, 34, 15, 8, 13, 13, 16, 14, 30, 14]);
    const MC = 14;
    const meses = resumoMensal(movs);
    let mr = 4;
    mb.set(q(MC) + mr, mr, 'Resumo mensal', S({ bold: true, size: 9, color: 'AAAAAA' })); mr++;
    const hMes = mr;
    mb.set(q(MC) + mr, mr, 'Mes', S({ bold: true, color: C.white, fill: C.brandDark }));
    mb.set(q(MC + 1) + mr, mr, 'Entradas (un)', S({ bold: true, color: C.white, fill: C.brand }));
    mb.set(q(MC + 2) + mr, mr, 'Saidas (un)', S({ bold: true, color: C.white, fill: '2F80ED' }));
    mb.set(q(MC + 3) + mr, mr, 'Receita', S({ bold: true, color: C.white, fill: C.amber }));
    meses.forEach((x, k) => {
      const rr = hMes + 1 + k;
      mb.set(q(MC) + rr, rr, x.label, S({}));
      mb.set(q(MC + 1) + rr, rr, x.entradas, S({ numFmt: FMT.int }));
      mb.set(q(MC + 2) + rr, rr, x.saidas, S({ numFmt: FMT.int }));
      mb.set(q(MC + 3) + rr, rr, x.receita, S({ numFmt: FMT.money }));
    });
    const mS = hMes + 1, mE = hMes + meses.length;
    charts.push({ sheet: 'Movimentacoes', from: { col: 0, row: 1 }, w: 880, h: 340, chart: {
      type: 'column', title: 'Entradas x Saidas por mes (unidades)', legend: 'b', valueTitle: 'Unidades',
      catRef: 'Movimentacoes!$' + q(MC) + '$' + mS + ':$' + q(MC) + '$' + mE,
      series: [
        { name: 'Entradas', ref: 'Movimentacoes!$' + q(MC + 1) + '$' + mS + ':$' + q(MC + 1) + '$' + mE, nameRef: 'Movimentacoes!$' + q(MC + 1) + '$' + hMes, color: C.brand, values: meses.map((x) => x.entradas), labels: meses.map((x) => x.label) },
        { name: 'Saidas', ref: 'Movimentacoes!$' + q(MC + 2) + '$' + mS + ':$' + q(MC + 2) + '$' + mE, nameRef: 'Movimentacoes!$' + q(MC + 2) + '$' + hMes, color: '2F80ED', values: meses.map((x) => x.saidas), labels: meses.map((x) => x.label) },
      ],
    }});
    charts.push({ sheet: 'Movimentacoes', from: { col: 0, row: 19 }, w: 880, h: 300, chart: {
      type: 'line', title: 'Receita de vendas por mes', legend: 'b', valueTitle: 'Receita', numFmt: FMT.money,
      catRef: 'Movimentacoes!$' + q(MC) + '$' + mS + ':$' + q(MC) + '$' + mE,
      series: [{ name: 'Receita', ref: 'Movimentacoes!$' + q(MC + 3) + '$' + mS + ':$' + q(MC + 3) + '$' + mE, nameRef: 'Movimentacoes!$' + q(MC + 3) + '$' + hMes, color: C.amber, fmt: FMT.money, values: meses.map((x) => x.receita), labels: meses.map((x) => x.label) }],
    }});
    XLSX.utils.book_append_sheet(wb, mb.done(), 'Movimentacoes');

    /* ===== CURVA ABC ===== */
    const ab = sheetBuilder('Curva ABC');
    titleBlock(ab, 'Curva ABC — capital imobilizado', 'Produtos ordenados pelo valor em estoque. Classe A ate 80% do valor acumulado, B ate 95%, C o restante.');
    headerRow(ab, 4, ['#', 'Produto', 'Categoria', 'Saldo', 'Custo unit.', 'Valor em custo', '% do total', '% acumulado', 'Classe']);
    const totalABC = cat.reduce((a, p) => a + p.valorCusto, 0) || 1;
    const abcList = [...cat].sort((a, b) => b.valorCusto - a.valorCusto);
    let acc = 0;
    const classeCor = { A: C.brand, B: C.amber, C: '9E9E9E' };
    abcList.forEach((p, i) => {
      const rr = 5 + i;
      const pct = p.valorCusto / totalABC;
      acc += pct;
      const cls = acc <= 0.8 ? 'A' : acc <= 0.95 ? 'B' : 'C';
      ab.set('A' + rr, rr, i + 1, S({ border: 'hair', align: 'center' }));
      ab.set('B' + rr, rr, p.nome, HAIR);
      ab.set('C' + rr, rr, p.categoria, HAIR);
      ab.set('D' + rr, rr, p.saldo, S({ border: 'hair', numFmt: FMT.int }));
      ab.set('E' + rr, rr, p.custo, S({ border: 'hair', numFmt: FMT.money }));
      ab.set('F' + rr, rr, p.valorCusto, S({ border: 'hair', numFmt: FMT.money, bold: true }));
      ab.set('G' + rr, rr, pct, S({ border: 'hair', numFmt: FMT.pct }));
      ab.set('H' + rr, rr, acc, S({ border: 'hair', numFmt: FMT.pct }));
      ab.set('I' + rr, rr, cls, S({ border: 'hair', bold: true, align: 'center', color: classeCor[cls] }));
    });
    const abcEnd = 5 + Math.max(abcList.length, 1) - 1;
    ab.widths([6, 38, 16, 10, 14, 16, 11, 12, 8]);
    let accP = 0;
    const acumVals = abcList.map((p) => { accP += p.valorCusto / totalABC; return E.round3(accP); });
    charts.push({ sheet: 'Curva ABC', from: { col: 0, row: abcEnd + 2 }, w: 920, h: 360, chart: {
      type: 'column', title: 'Curva ABC — % do valor acumulado', legend: null, valueTitle: '% acumulado', numFmt: FMT.pctSimple,
      catRef: 'Curva ABC!$B$5:$B$' + abcEnd,
      series: [{ name: '% acumulado', ref: 'Curva ABC!$H$5:$H$' + abcEnd, nameRef: 'Curva ABC!$H$4', color: C.brand, fmt: FMT.pctSimple, values: abcList.length ? acumVals : [0], labels: abcList.length ? abcList.map((p) => corte(p.nome, 16)) : ['Sem produtos'] }],
    }});
    XLSX.utils.book_append_sheet(wb, ab.done(), 'Curva ABC');

    /* ===== COMPRAS ===== */
    const rb = sheetBuilder('Compras');
    titleBlock(rb, 'Plano de compras', 'Ponto = max(minimo, consumo/dia x prazo + seguranca). Sugestao repoe o alvo = max(minimo x 2, consumo/dia x (prazo + 30) + seguranca).');
    headerRow(rb, 4, ['SKU', 'Produto', 'Fornecedor', 'Saldo', 'Consumo/dia', 'Prazo (dias)', 'Seguranca', 'Ponto de pedido', 'Sugestao', 'Custo estimado', 'Pedir ate', 'Entrega prevista', 'Status']);
    const plano = E.planoCompras(state, 30);
    const estiloStatus = {
      ruptura: S({ border: 'hair', fill: C.zerado, color: C.red, bold: true, align: 'center' }),
      comprar: S({ border: 'hair', fill: C.baixo, color: '8A5A00', bold: true, align: 'center' }),
      atencao: S({ border: 'hair', fill: 'E9F1FD', color: '1F5FB8', align: 'center' }),
      ok: S({ border: 'hair', fill: C.ok, color: C.brandDark, align: 'center' }),
    };
    const rotuloStatus = { ruptura: 'Ruptura', comprar: 'Comprar', atencao: 'Atencao', ok: 'OK' };
    plano.forEach((p, i) => {
      const rr = 5 + i;
      rb.set('A' + rr, rr, p.sku, HAIR);
      rb.set('B' + rr, rr, p.nome, HAIR);
      rb.set('C' + rr, rr, p.fornecedor || '', HAIR);
      rb.set('D' + rr, rr, p.saldo, S({ border: 'hair', numFmt: FMT.int, bold: true, color: p.saldo <= 0 ? C.red : C.ink }));
      rb.set('E' + rr, rr, p.mediaDiaria, S({ border: 'hair', numFmt: '0.00' }));
      rb.set('F' + rr, rr, p.leadTime, S({ border: 'hair', numFmt: FMT.int, align: 'center' }));
      rb.set('G' + rr, rr, p.seguranca, S({ border: 'hair', numFmt: FMT.int }));
      rb.set('H' + rr, rr, p.ponto, S({ border: 'hair', numFmt: FMT.int }));
      rb.set('I' + rr, rr, p.comprar, S({ border: 'hair', numFmt: FMT.int, bold: true, fill: p.comprar ? C.brandSoft : C.white }));
      rb.set('J' + rr, rr, p.custoCompra, S({ border: 'hair', numFmt: FMT.money }));
      rb.set('K' + rr, rr, p.comprar ? p.pedirEm : '', S({ border: 'hair', numFmt: FMT.date, align: 'center' }));
      rb.set('L' + rr, rr, p.comprar ? p.entregaEm : '', S({ border: 'hair', numFmt: FMT.date, align: 'center' }));
      rb.set('M' + rr, rr, rotuloStatus[p.urgencia] || 'OK', estiloStatus[p.urgencia] || estiloStatus.ok);
    });
    const rEnd = 5 + Math.max(plano.length, 1) - 1;
    if (plano.length) {
      const tr = rEnd + 1;
      rb.set('B' + tr, tr, 'TOTAL', S({ bold: true, fill: C.gray, align: 'right' }));
      rb.formula('I', tr, 'SUM(I5:I' + rEnd + ')', S({ bold: true, fill: C.gray, numFmt: FMT.int }));
      rb.formula('J', tr, 'SUM(J5:J' + rEnd + ')', S({ bold: true, fill: C.gray, numFmt: FMT.money }));
    }
    rb.widths([12, 36, 18, 11, 12, 11, 11, 13, 12, 15, 12, 14, 11]);
    rb.autofilter('A4:M' + rEnd);
    XLSX.utils.book_append_sheet(wb, rb.done(), 'Compras');

    /* ===== CATEGORIAS ===== */
    const cb = sheetBuilder('Categorias');
    titleBlock(cb, 'Estoque por categoria', 'Consolidado por categoria de produto.');
    headerRow(cb, 4, ['Categoria', 'Produtos', 'Unidades', 'Valor em custo', 'Valor em venda', 'Share do valor']);
    const catAgg = agregarCategorias(cat);
    catAgg.forEach((x, i) => {
      const rr = 5 + i;
      cb.set('A' + rr, rr, x.categoria, HAIR);
      cb.set('B' + rr, rr, x.produtos, S({ border: 'hair', numFmt: FMT.int }));
      cb.set('C' + rr, rr, x.unidades, S({ border: 'hair', numFmt: FMT.int }));
      cb.set('D' + rr, rr, x.custo, S({ border: 'hair', numFmt: FMT.money }));
      cb.set('E' + rr, rr, x.venda, S({ border: 'hair', numFmt: FMT.money }));
      cb.set('F' + rr, rr, E.round3(x.custo / totalABC), S({ border: 'hair', numFmt: FMT.pct }));
    });
    const cEnd = 5 + Math.max(catAgg.length, 1) - 1;
    cb.widths([24, 11, 12, 16, 16, 14]);
    charts.push({ sheet: 'Categorias', from: { col: 0, row: cEnd + 2 }, w: 520, h: 340, chart: {
      type: 'column', title: 'Valor em estoque (custo) por categoria', legend: null, valueTitle: 'Valor', numFmt: FMT.money,
      catRef: 'Categorias!$A$5:$A$' + cEnd,
      series: [{ name: 'Valor em custo', ref: 'Categorias!$D$5:$D$' + cEnd, nameRef: 'Categorias!$D$4', color: C.brand, fmt: FMT.money, values: catAgg.length ? catAgg.map((x) => x.custo) : [0], labels: catAgg.length ? catAgg.map((x) => x.categoria) : ['Sem dados'] }],
    }});
    charts.push({ sheet: 'Categorias', from: { col: 0, row: cEnd + 20 }, w: 520, h: 340, chart: {
      type: 'doughnut', title: 'Participacao por categoria', legend: 'r', numFmt: FMT.money,
      catRef: 'Categorias!$A$5:$A$' + cEnd,
      series: [{ name: 'Valor em custo', ref: 'Categorias!$D$5:$D$' + cEnd, nameRef: 'Categorias!$D$4', fmt: FMT.money, colors: ['1B7F63', '2F80ED', 'E7A100', '9B51E0', 'EB5757', '00A3A3', 'F2994A'], values: catAgg.length ? catAgg.map((x) => x.custo) : [0], labels: catAgg.length ? catAgg.map((x) => x.categoria) : ['Sem dados'] }],
    }});
    XLSX.utils.book_append_sheet(wb, cb.done(), 'Categorias');

    /* ===== ALERTAS ===== */
    const al = sheetBuilder('Alertas');
    titleBlock(al, 'Alertas de estoque', 'Produtos zerados ou no nivel minimo — revisado em ' + stamp + '.');
    headerRow(al, 4, ['Prioridade', 'SKU', 'Produto', 'Saldo', 'Minimo', 'Situacao', 'Fornecedor']);
    const alerts = cat.filter((p) => p.status !== 'ok').sort((a, b) => (b.status === 'zerado') - (a.status === 'zerado') || a.saldo - b.saldo);
    alerts.forEach((p, i) => {
      const rr = 5 + i;
      al.set('A' + rr, rr, p.status === 'zerado' ? 'CRITICO' : 'ATENCAO', statusStyle(p.status));
      al.set('B' + rr, rr, p.sku, HAIR);
      al.set('C' + rr, rr, p.nome, HAIR);
      al.set('D' + rr, rr, p.saldo, S({ border: 'hair', numFmt: FMT.int, bold: true }));
      al.set('E' + rr, rr, p.minimo, S({ border: 'hair', numFmt: FMT.int }));
      al.set('F' + rr, rr, STATUS_LABEL[p.status], statusStyle(p.status));
      al.set('G' + rr, rr, p.fornecedor, HAIR);
    });
    al.widths([12, 12, 38, 10, 10, 12, 20]);
    XLSX.utils.book_append_sheet(wb, al.done(), 'Alertas');

    /* ===== INSTRUCOES ===== */
    const ib = sheetBuilder('Instrucoes');
    titleBlock(ib, 'Como usar esta planilha', empresa + ' — gerado pelo Controle de Estoque em ' + stamp + '.');
    const passos = [
      ['1. Cadastro', 'A aba Produtos tem um produto por linha: SKU, Produto, Categoria, Unidade, Custo unit., Preco de venda, Estoque minimo, Fornecedor, Prazo de entrega (Q) e Estoque de seguranca (R). Nao altere a coluna ID (O).'],
      ['2. Movimentacoes', 'Cada compra, venda ou contagem e uma linha na aba Movimentacoes. Entrada soma, Saida subtrai e Ajuste define o saldo contado. A coluna ID produto deve ser igual a coluna O da aba Produtos.'],
      ['3. Plano de compras', 'A aba Compras cruza o consumo medio dos ultimos 30 dias, o prazo do fornecedor e o estoque de seguranca. Ponto de pedido = max(minimo, consumo/dia x prazo + seguranca). A sugestao cobre o prazo + 30 dias.'],
      ['4. Estoque e indicadores', 'O saldo = entradas - saidas + ajustes. Dashboard, graficos, Curva ABC e Alertas refletem os dados no momento em que a planilha foi gerada.'],
      ['5. Importar de volta no app', 'Salve como .xlsx e use "Importar Excel" no app. As abas Produtos e Movimentacoes sao reconhecidas; registros com o mesmo ID sao atualizados sem duplicar.'],
      ['6. Graficos e fotos', 'Os 10 graficos sao nativos do Excel (editaveis). A coluna P traz a foto do produto como imagem embutida, nao como formula ou link; o arquivo continua offline.'],
      ['7. Backup', 'Exporte uma copia por semana. O navegador guarda os dados localmente; sem backup, limpar os dados do navegador apaga tudo.'],
    ];
    passos.forEach((p, i) => {
      const rr = 4 + i * 3;
      ib.set('A' + rr, rr, p[0], S({ bold: true, color: C.brandDark, size: 12 }));
      ib.set('A' + (rr + 1), rr + 1, p[1], S({ size: 10, wrap: true, valign: 'top', color: C.ink }));
      ib.merge('A' + (rr + 1), 'F' + (rr + 1));
      ib.rowHeight(rr + 1, 40);
    });
    ib.widths([16, 40, 18, 18, 18, 18]);
    XLSX.utils.book_append_sheet(wb, ib.done(), 'Instrucoes');

    wb._charts = charts;
    wb._images = imagens;
    return wb;
  }

  /* ---------- injecao dos graficos no pacote OOXML ---------- */
  const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
  const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
  const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const CT_DRAW = 'application/vnd.openxmlformats-officedocument.drawing+xml';
  const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

  function sheetFileIndex(wb, idx) {
    const wbXml = wb.files['xl/workbook.xml'];
    const tags = wbXml.match(/<sheet [^>]*r:id="rId\d+"[^>]*\/>/g) || [];
    const id = (tags[idx] || '').match(/r:id="(rId\d+)"/);
    if (!id) return idx + 1;
    const rels = wb.files['xl/_rels/workbook.xml.rels'];
    const t = rels.match(new RegExp('Id="' + id[1] + '"[^>]*Target="([^"]+)"'));
    const mm = t && t[1].match(/sheet(\d+)\.xml/);
    return mm ? +mm[1] : idx + 1;
  }

  const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

  /** Decodifica data URL raster em bytes para xl/media. */
  function dataUrlImagem(dataUrl) {
    const m = /^data:image\/(png|jpe?g);base64,([A-Za-z0-9+/=\s]+)$/i.exec(String(dataUrl || ''));
    if (!m) return null;
    const ext = m[1].toLowerCase() === 'png' ? 'png' : 'jpg';
    try {
      const b64 = m[2].replace(/\s+/g, '');
      const bin = typeof atob === 'function' ? atob(b64) : Buffer.from(b64, 'base64').toString('binary');
      if (!bin.length) return null;
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      return { ext, bytes };
    } catch (e) { return null; }
  }

  /** Imagem ancorada na celula (twoCellAnchor) com tamanho fixo em EMU. */
  function picAnchorXml(rid, id, nome, row, col) {
    const EMU = 9525, PAD = 4, LADO = 32;
    const off = PAD * EMU, size = LADO * EMU;
    const descr = esc(String(nome || 'Produto').slice(0, 120));
    return '<xdr:twoCellAnchor editAs="oneCell">' +
      '<xdr:from><xdr:col>' + col + '</xdr:col><xdr:colOff>' + off + '</xdr:colOff><xdr:row>' + row + '</xdr:row><xdr:rowOff>' + off + '</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>' + col + '</xdr:col><xdr:colOff>' + (off + size) + '</xdr:colOff><xdr:row>' + row + '</xdr:row><xdr:rowOff>' + (off + size) + '</xdr:rowOff></xdr:to>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + id + '" name="Foto ' + id + '" descr="' + descr + '"/>' +
      '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
      '<xdr:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
      '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + size + '" cy="' + size + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>';
  }

  function injectCharts(wb, charts, images) {
    if (!wb.files && global.XLSX && XLSX.CFB) { var _cfb = XLSX.CFB.read(XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' }), { type: 'buffer' }); wb.files = {}; for (var _i = 1; _i < _cfb.FullPaths.length; ++_i) { var _fp = _cfb.FullPaths[_i]; if (/\/$/.test(_fp)) continue; var _fi = _cfb.FileIndex[_i]; wb.files[_fp.replace(/^Root Entry\//, '')] = _fi && _fi.content ? new TextDecoder('utf-8').decode(_fi.content) : ''; } }
    const lista = charts || [];
    const fotos = (images || []).filter((im) => im && im.dataUrl && im.sheet);
    if (!lista.length && !fotos.length) return wb;

    const bySheet = new Map();
    const grupo = (nome) => {
      if (!bySheet.has(nome)) bySheet.set(nome, { charts: [], images: [] });
      return bySheet.get(nome);
    };
    lista.forEach((c) => grupo(c.sheet).charts.push(c));
    fotos.forEach((im) => grupo(im.sheet).images.push(im));

    let ct = wb.files['[Content_Types].xml'];
    const defs = [];
    if (!/Extension="jpg"/i.test(ct)) defs.push('<Default Extension="jpg" ContentType="image/jpeg"/>');
    if (!/Extension="jpeg"/i.test(ct)) defs.push('<Default Extension="jpeg" ContentType="image/jpeg"/>');
    if (!/Extension="png"/i.test(ct)) defs.push('<Default Extension="png" ContentType="image/png"/>');
    const overrides = [];
    let drawingId = 0, mediaN = 0;

    for (const [sheetName, g] of bySheet) {
      const idx = wb.SheetNames.indexOf(sheetName);
      if (idx < 0) continue;
      const imagens = g.images.map((im) => ({ im, arq: dataUrlImagem(im.dataUrl) })).filter((x) => x.arq);
      if (!g.charts.length && !imagens.length) continue;

      const num = sheetFileIndex(wb, idx);
      const np = 'xl/worksheets/sheet' + num + '.xml';
      const relsFile = 'xl/worksheets/_rels/sheet' + num + '.xml.rels';
      let rels = wb.files[relsFile] || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
      let maxRid = 0;
      rels.replace(/Id="rId(\d+)"/g, (m, n) => { maxRid = Math.max(maxRid, +n); return m; });
      const drawRel = 'rId' + (maxRid + 1);
      drawingId++;
      const drawingFile = 'drawing' + drawingId + '.xml';
      rels = rels.replace('</Relationships>', '<Relationship Id="' + drawRel + '" Type="' + REL_DRAWING + '" Target="../drawings/' + drawingFile + '"/></Relationships>');
      wb.files[relsFile] = rels;
      wb.files[np] = wb.files[np].replace('</worksheet>', '<drawing r:id="' + drawRel + '"/></worksheet>');

      let anchors = '';
      let drawRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
      let ridN = 0, picId = 0;
      g.charts.forEach((c, k) => {
        ridN++;
        const rid = 'rId' + ridN;
        const chartFile = 'chart' + drawingId + '_' + (k + 1) + '.xml';
        wb.files['xl/charts/' + chartFile] = chartXml(c.chart);
        drawRels += '<Relationship Id="' + rid + '" Type="' + REL_CHART + '" Target="../charts/' + chartFile + '"/>';
        overrides.push('<Override PartName="/xl/charts/' + chartFile + '" ContentType="' + CT_CHART + '"/>');
        anchors += anchorXml(rid, k + 1, c.from, c.w, c.h);
      });
      imagens.forEach(({ im, arq }) => {
        ridN++;
        picId++;
        mediaN++;
        const media = 'xl/media/foto' + mediaN + '.' + arq.ext;
        wb.files[media] = arq.bytes;
        drawRels += '<Relationship Id="rId' + ridN + '" Type="' + REL_IMAGE + '" Target="../media/foto' + mediaN + '.' + arq.ext + '"/>';
        anchors += picAnchorXml('rId' + ridN, g.charts.length + picId, im.nome, im.row, im.col);
      });
      wb.files['xl/drawings/_rels/' + drawingFile + '.rels'] = drawRels + '</Relationships>';
      wb.files['xl/drawings/' + drawingFile] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<xdr:wsDr xmlns:xdr="' + NS_XDR + '" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + anchors + '</xdr:wsDr>';
      overrides.push('<Override PartName="/xl/drawings/' + drawingFile + '" ContentType="' + CT_DRAW + '"/>');
    }

    if (defs.length) {
      const pos = ct.indexOf('>', ct.indexOf('<Types')) + 1;
      ct = ct.slice(0, pos) + defs.join('') + ct.slice(pos);
    }
    wb.files['[Content_Types].xml'] = ct.replace('</Types>', overrides.join('') + '</Types>');
    return wb;
  }

  function safeName(s) {
    return String(s || 'arquivo').replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, '_').slice(0, 60);
  }

  /* ---------- preparador de arquivos do zip ---------- */
  async function prepareFiles(wb) {
    if (wb.files) return;
    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const buf = out instanceof Uint8Array ? out : new Uint8Array(out);
    wb.files = await unzip(buf);
  }

  /** Leitor de zip minimo (sem dependencias) — devolve { caminho: texto }. */
  async function unzip(buf) {
    let eocd = -1;
    for (let i = buf.length - 22; i >= Math.max(0, buf.length - 66000); i--) {
      if (buf[i] === 0x50 && buf[i + 1] === 0x4b && buf[i + 2] === 0x05 && buf[i + 3] === 0x06) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('Arquivo xlsx invalido (sem fim de diretorio)');
    const dv = new DataView(buf.buffer, buf.byteOffset, buf.length);
    const u16 = (o) => dv.getUint16(o, true);
    const u32 = (o) => dv.getUint32(o, true);
    const count = u16(eocd + 10);
    let off = u32(eocd + 16);
    const dec = new TextDecoder('utf-8');
    const files = {};
    for (let n = 0; n < count; n++) {
      if (buf[off] !== 0x50 || buf[off + 1] !== 0x4b || buf[off + 2] !== 0x01 || buf[off + 3] !== 0x02) break;
      const method = u16(off + 10);
      const csize = u32(off + 20);
      const nlen = u16(off + 28);
      const xlen = u16(off + 30);
      const clen = u16(off + 32);
      const lho = u32(off + 42);
      const name = dec.decode(buf.subarray(off + 46, off + 46 + nlen));
      const dataOff = lho + 30 + u16(lho + 26) + u16(lho + 28);
      const raw = buf.subarray(dataOff, dataOff + csize);
      const bytes = method === 8 ? await inflateRaw(raw) : raw;
      files[name] = /\.(png|jpe?g|gif|webp|bmp)$/i.test(name) ? bytes : dec.decode(bytes);
      off += 46 + nlen + xlen + clen;
    }
    return files;
  }

  /** Inflate (RFC 1951) com suporte a Blob e DecompressionStream. */
  async function inflateRaw(raw) {
    const ds = new DecompressionStream('deflate-raw');
    const stream = new Blob([raw]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  /** Gerador de zip (deflate via CompressionStream) — para reempacotar o xlsx. */
  async function zipFiles(files) {
    const enc = new TextEncoder();
    const names = Object.keys(files);
    const locals = [];
    const central = [];
    let offset = 0;
    for (const name of names) {
      const nameBuf = enc.encode(name);
      const { data, method, origin } = await deflate(files[name]);
      const crc = crc32(origin);
      const lh = new Uint8Array(30 + nameBuf.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0, true);
      lv.setUint16(8, method, true);
      lv.setUint16(10, 0, true); lv.setUint16(12, 0x21, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, origin.length, true);
      lv.setUint16(26, nameBuf.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBuf, 30);
      const ch = new Uint8Array(46 + nameBuf.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true); cv.setUint16(6, 20, true);
      cv.setUint16(8, 0, true);
      cv.setUint16(10, method, true);
      cv.setUint16(12, 0, true); cv.setUint16(14, 0x21, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, origin.length, true);
      cv.setUint16(28, nameBuf.length, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBuf, 46);
      locals.push(lh, data);
      central.push(ch);
      offset += lh.length + data.length;
    }
    const cdSize = central.reduce((a, c) => a + c.length, 0);
    const end = new Uint8Array(22);
    const ev = new DataView(end.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, names.length, true);
    ev.setUint16(10, names.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    const all = locals.concat(central, [end]);
    const total = all.reduce((a, c) => a + c.length, 0);
    const out = new Uint8Array(total);
    let p = 0;
    for (const c of all) { out.set(c, p); p += c.length; }
    return out;
  }

  async function deflate(str) {
    const input = typeof str === 'string' ? new TextEncoder().encode(str) : (str instanceof Uint8Array ? str : new TextEncoder().encode(String(str)));
    if (typeof CompressionStream === 'undefined') return { data: input, method: 0, origin: input };
    const cs = new CompressionStream('deflate-raw');
    const stream = new Blob([input]).stream().pipeThrough(cs);
    const data = new Uint8Array(await new Response(stream).arrayBuffer());
    return { data, method: 8, origin: input };
  }

  let CRC_TABLE = null;
  function crc32(bytes) {
    if (!CRC_TABLE) {
      CRC_TABLE = new Uint32Array(256);
      for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
        CRC_TABLE[n] = c >>> 0;
      }
    }
    let crc = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  /** Programa principal: monta o arquivo e dispara o download. */
  async function downloadXlsx(state) {
    const wb = buildWorkbook(state);
    await prepareFiles(wb);
    const charts = wb._charts || [];
    const fotos = wb._images || [];
    delete wb._charts;
    delete wb._images;
    injectCharts(wb, charts, fotos);
    const bytes = await zipFiles(wb.files);
    const nome = 'Estoque_' + safeName(state.config.empresa || 'empresa') + '_' + E.fileStamp() + '.xlsx';
    downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), nome);
    return nome;
  }

  /** Template simples (CSV-compativel) para cadastro em lote. */
  async function downloadTemplate() {
    const linhas = [
      ['SKU', 'Produto', 'Categoria', 'Unidade', 'Custo unit.', 'Preco de venda', 'Estoque', 'Estoque minimo', 'Fornecedor', 'Prazo (dias)', 'Seguranca'],
      ['SKU-001', 'Exemplo de produto', 'Categoria', 'un', '10,50', '29,90', '25', '5', 'Fornecedor X', '7', '3'],
    ];
    const csv = '\uFEFF' + linhas.map((l) => l.map((c) => /[;"\n]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c).join(';')).join('\r\n');
    downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), 'modelo_importacao_estoque.csv');
  }

  global.ExcelExport = { buildWorkbook, injectCharts, chartXml, safeName, PALETTE, prepareFiles, unzip, zipFiles, downloadXlsx, downloadTemplate, downloadBlob };
})(typeof window !== 'undefined' ? window : globalThis);

