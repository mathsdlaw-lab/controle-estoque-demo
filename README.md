# EstoquePro — gestor de estoque e compras com Excel

**Demo online:** [mathsdlaw-lab.github.io/controle-estoque-demo](https://mathsdlaw-lab.github.io/controle-estoque-demo/) — dados de exemplo carregados no primeiro acesso, sem cadastro.

Aplicativo web de **gestão de estoque e compras** que roda **100% offline**, sem build, sem servidor e sem banco de dados externo. Os dados ficam no `localStorage` do navegador e podem ser exportados para uma planilha `.xlsx` formatada, com **10 gráficos nativos do Excel** editáveis, **plano de compras**, **fotos dos produtos embutidas** e autofiltro, ou para CSV. Também é possível importar planilhas e CSVs de volta para o app.

## Recursos

- **Painel** com capital em estoque, compras prioritárias, saídas do período, cobertura estimada, fluxo diário de entradas e saídas, situação do estoque, receita por categoria e capital por produto.
- **Plano de compras** que combina consumo médio de 30 dias, prazo de entrega do fornecedor, estoque de segurança e ponto de pedido. Mostra o que comprar, quanto, o custo estimado, a data de pedido e a previsão de entrega; o botão **Comprar** já abre a entrada com quantidade e custo preenchidos.
- **Produtos** com busca, filtros por categoria/status, ordenação por coluna, cadastro/edição, drawer de detalhes com histórico e ações rápidas.
- **Fotos do produto**: escolha por arquivo, arraste e solte ou cole do clipboard; a imagem é recortada em quadrado, reduzida para 480×480 e comprimida em JPEG. Miniatura na tabela, foto no drawer e imagem nativa na planilha Excel.
- **Movimentações** de entrada, saída e ajuste, com saldo projetado antes de salvar, bloqueio de quantidade inválida, aviso de saldo negativo e histórico paginado.
- **Relatórios** com curva ABC, previsão de consumo/reposição, resumo por categoria e exportação.
- **Integração com Excel**: 8 abas formatadas, fórmulas, autofiltro, painéis congelados, 10 gráficos nativos (colunas, barras, linhas e rosca), plano de compras com prazos e fotos embutidas na coluna P de Produtos, prontos para editar no Excel, LibreOffice, Google Planilhas ou Excel Online.
- **Importação** de `.xlsx`, `.xls` e `.csv` com detecção automática de colunas, prévia, mesclagem por SKU/nome e criação de saldo inicial.
- **Backup/restauração** em JSON e exportação CSV.
- **Acessibilidade e teclado**: navegação por foco visível, `Esc` fecha modais/drawer, `/` foca a busca e `N` abre uma nova movimentação.

## Como usar

1. Abra `index.html` com dois cliques (funciona via `file://`) **ou** sirva a pasta com `node tools/serve.mjs` e acesse `http://127.0.0.1:5178`.
2. Na primeira execução o app carrega um catálogo de exemplo com 20 produtos e ~950 movimentações para demonstrar os gráficos.
3. Use **Configurações → Limpar todos os dados** para começar do zero (baixe um backup antes).

> O servidor `tools/serve.mjs` é opcional: existe apenas para desenvolvimento local com `cache-control: no-store`.

## Estrutura

```
index.html            Estrutura das telas e modais
css/style.css         Tema, layout responsivo e componentes
js/store.js           Estado, persistência, parsing PT-BR e dados de exemplo
js/analytics.js       KPIs, fluxo diário, curva ABC, previsão e categorias
js/charts.js          Gráficos SVG próprios (colunas, barras, rosca, linha)
js/excel.js           Geração do .xlsx, estilos, fórmulas e gráficos nativos
js/import.js          Leitura de xlsx/csv, mapeamento e mesclagem
js/app.js             Renderização, eventos, modais, drawer e toasts
lib/xlsx.full.min.js  SheetJS 0.18.5 (Apache-2.0, ver lib/LICENSE)
tests/                Suíte automatizada em Node (40 casos)
tools/serve.mjs       Servidor estático opcional
```

## Dados e persistência

- Chave do `localStorage`: `estoque-prox.v1`; formato versionado (`SCHEMA_VERSION = 4`).
- Estrutura: `{ meta, config, produtos[], movimentacoes[] }`.
- O saldo **não** é armazenado: é sempre recalculado a partir das movimentações (`entrada` soma, `saida` subtrai, `ajuste` soma/subtrai pelo sinal).
- Backup JSON inclui `data` com catálogo, histórico, configuração e metadados; a restauração aceita o pacote completo ou o objeto interno.
- Cada foto fica no produto como data URL JPEG (até 400.000 caracteres, ~285 KB); o `localStorage` do navegador tem cota de ~5 MB, suficiente para dezenas de fotos.

## Importação

Colunas reconhecidas (com aliases em português): `SKU`, `Produto`/`Nome`, `Categoria`, `Unidade`, `Custo`, `Preço`/`Venda`, `Estoque`/`Saldo`, `Mínimo`, `Prazo de entrega`, `Estoque de segurança`, `Fornecedor`, `Local`, `Código de barras`, `Observações`.

- Limite de 25 MB e 20.000 linhas por arquivo.
- Produtos existentes são atualizados pelo SKU (ou pelo nome, quando não há SKU).
- Saldo informado para produto **novo** gera uma movimentação de `Saldo inicial`; para produto existente o saldo é preservado, a menos que a opção de ajustar o estoque pelo saldo da planilha seja marcada (gera `Ajuste por importação`).
- A importação mostra uma prévia com o mapeamento antes de aplicar.
- Fotos já cadastradas são preservadas ao atualizar um produto por SKU/nome. O SheetJS não lê imagens de dentro do `.xlsx`, então fotos não são importadas da planilha.

## Exportação Excel

O arquivo é montado com SheetJS e depois **pós-processado**: o `.xlsx` é descompactado, os desenhos e gráficos OOXML são injetados, os relacionamentos e `[Content_Types].xml` são atualizados e o arquivo é recompactado (ZIP próprio com `CompressionStream` + CRC32).

| Aba | Conteúdo | Gráficos |
| --- | --- | --- |
| Dashboard | KPIs, fluxo diário, situação, categorias, top produtos | 4 |
| Produtos | Cadastro, status, valores e totais | 1 |
| Movimentações | Histórico completo + resumo mensal | 2 |
| Curva ABC | Classificação por valor + acumulado | 1 |
| Compras | Ponto de pedido, sugestão, prazo e datas de entrega | — |
| Categorias | Consolidado por categoria | 2 |
| Alertas | Produtos críticos | — |
| Instruções | Passo a passo para editar/reimportar | — |

Os gráficos usam referências reais das planilhas, então continuam ligados aos dados após a edição.

As fotos são gravadas como imagens OOXML nativas (`xl/media/fotoN.jpg|png`, `<xdr:pic>` em `xl/drawings/drawingN.xml`), ancoradas na coluna **P** com 32×32 px e `editAs="oneCell"`. Assim a imagem se move junto com a linha, sem fórmulas ou links externos. Formatos aceitos no envio: JPG, PNG e WebP (até 8 MB); o app sempre exporta JPEG otimizado. Na aba Produtos, **Q** guarda o prazo de entrega e **R** o estoque de segurança.

## Publicação (GitHub Pages)

O site é publicado direto do branch `main`, sem build:

- Repositório: [github.com/mathsdlaw-lab/controle-estoque-demo](https://github.com/mathsdlaw-lab/controle-estoque-demo)
- Pages: branch `main`, pasta `/` → [demo online](https://mathsdlaw-lab.github.io/controle-estoque-demo/)
- Para atualizar: `git push` no `main`; o Pages recompila em cerca de um minuto.

## Testes

```
node tests/run.mjs
```

A suíte cobre regras de negócio (saldo, parsing, curva ABC, previsão), plano de compras (ponto de pedido, segurança, sugestão e datas), importação (incluindo preservação de fotos), normalização de imagens, estrutura do workbook, endereços de célula, injeção de gráficos e fotos, content types, round-trip de valores e integridade do ZIP. São **40 casos**, sem dependências externas.

## Limitações

- Os dados vivem no navegador: limpar os dados do site remove o catálogo (use backup).
- Não há sincronização entre dispositivos nem multiusuário.
- O arquivo `.xlsx` é gerado no navegador; em máquinas muito antigas o download pode levar alguns segundos.
- Gráficos nativos são editáveis no Excel/LibreOffice recentes; visualizadores muito simples podem exibir apenas a tabela.
- As fotos são otimizadas para miniatura: no Excel aparecem com 32 px e não substituem um catálogo de imagens em alta resolução.
- O prazo de entrega é informado manualmente por produto. O app não consulta transportadora nem fornecedor: a data de entrega é uma previsão baseada nesse prazo, não uma promessa logística.
- Ainda não há pedidos de compra formais, aprovação por alçada ou integração com ERP; o plano serve como recomendação operacional e registro de entrada.

## Licença

Código do aplicativo: uso livre no projeto. SheetJS: Apache-2.0 (`lib/LICENSE`).
