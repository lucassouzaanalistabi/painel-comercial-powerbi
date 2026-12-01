# Painel Comercial · Power BI

Painel comercial de uma distribuidora: quanto faturou, com que margem, se está batendo a meta e como está contra o ano anterior, por mês, região, categoria e produto.

> **Todos os dados são fictícios.** A "Distribuidora Modelo", os clientes, os vendedores, os produtos e os valores foram gerados pelo `gerar_dados.py` deste repositório.


## O que o painel responde
- Faturamento, margem bruta, % da meta e variação contra o mesmo período do ano anterior
- Faturamento contra a meta, mês a mês
- Quais regiões estão acima ou abaixo da meta (verde ≥ 100%, laranja ≥ 95%, vermelho abaixo)
- Mix de faturamento por categoria e os 8 produtos que mais faturam, com a margem de cada um

## Modelo
Esquema estrela com duas tabelas fato e nove relacionamentos 1 → muitos, todos com filtro em direção única:
```
dCalendario ─┬─> fVendas <─┬─ dProduto <── dCategoria ──┐
             │             ├─ dCliente <── dRegiao ─────┤
             │             └─ dVendedor                 │
             └─> fMetas <───────────────────────────────┘  (meta por mês × região × categoria)
```
- **fVendas**: pedidos com quantidade, preço de tabela, desconto, receita e custo
- **fMetas**: meta mensal por região e categoria. Como dRegiao e dCategoria filtram vendas e metas juntas, o % da meta funciona em qualquer recorte de região ou categoria
- **dCalendario, dRegiao, dCategoria**: tabelas calculadas em DAX. O calendário vai de dez/2024 a nov/2026 e tem a coluna Período ("Últimos 12 meses" / "12 meses anteriores")
- **_Medidas**: Faturamento, Custo, Lucro Bruto, Margem Bruta %, Pedidos, Ticket Médio, Clientes Positivados, Faturamento AA, Var % AA, Meta, % Meta e a cor condicional do % Meta

## Como abrir
1. Abra `pbip/Comercial.pbip` numa versão recente do Power BI Desktop (formato de projeto, com modelo em TMDL e relatório em PBIR).
2. O modelo lê a planilha [`dados/base-distribuidora-modelo.xlsx`](dados/) (abas fVendas, dProduto, dCliente, dVendedor e fMetas) na pasta indicada pelo parâmetro **PastaDados**. O padrão é `C:\dados\distribuidora-modelo\`.
3. **Aponte o PastaDados para a pasta `dados` deste repositório** (ou copie a planilha para `C:\dados\distribuidora-modelo\`): Página Inicial › Transformar dados › Editar parâmetros. O caminho precisa terminar com `\`. Também dá para editar direto em `pbip/Comercial.SemanticModel/definition/expressions.tmdl`.
4. Clique em **Atualizar**.

## Conferência
Com o período "Últimos 12 meses" (dez/2025 a nov/2026) e nenhum outro filtro:
- Faturamento R$ 28,81 mi · Margem bruta 24,1% · % da meta 102,6% · Var % AA +12,4%
- Com um produto selecionado, o % da meta fica em branco de propósito, porque a meta não é por produto

## Os dados fictícios
`gerar_dados.py` cria a base: 180 clientes ("Mercado 014", "Padaria 027"...), 20 produtos em 5 categorias, 12 vendedores e 5 regiões, de dez/2024 a nov/2026. São cerca de 57 mil linhas de venda e 11 mil pedidos, com sazonalidade e meta por mês × região × categoria. Ele grava em `dados/` a planilha, os mesmos dados em CSV (para Qlik ou outra ferramenta) e a base agregada da demonstração interativa do site da Infolytics, que usa exatamente os mesmos números.

## Estrutura
```
gerar_dados.py               gera toda a base fictícia
dados/                       planilha usada pelo modelo + CSV + base da demonstração web
docs/                        medidas.dax, temas Infolytics e carga-qlik.qvs (a mesma base em Qlik)
pbip/
  Comercial.pbip
  Comercial.SemanticModel/   modelo (TMDL): tabelas, medidas, relacionamentos, parâmetro PastaDados
  Comercial.Report/          relatório (PBIR): página 1280 × 720, 11 visuais, tema Infolytics
```
O `.gitignore` deixa de fora o cache local do Power BI (`.pbi/cache.abf` e `.pbi/localSettings.json`).

Feito por Lucas Souza e Silva · [Infolytics](https://www.infolytics.com.br) · [@dadoscomlucass](https://www.instagram.com/dadoscomlucass/)
