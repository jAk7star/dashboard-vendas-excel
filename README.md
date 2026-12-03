# Dashboard de Vendas no Excel

Projeto desenvolvido para o desafio de criação de um **Dashboard de Desempenho de Vendas** no Excel, com foco em organização estruturada de dados, cálculos dinâmicos e visualização clara para tomada de decisão.

## Estrutura do Projeto

- `dashboard_vendas.xlsx`: Arquivo Excel concluído contendo o dashboard interativo, tabelas dinâmicas por fórmulas e base de dados.
- `gerar_dashboard.py`: Script em Python (`openpyxl`) utilizado para gerar a base de dados simulada e construir toda a estrutura do arquivo Excel de forma reproduzível.
- `README.md`: Documentação do projeto.

## Estrutura da Planilha (`dashboard_vendas.xlsx`)

O arquivo Excel é dividido em **3 abas** integradas por fórmulas:

1. **`Dashboard`**
   - **Cartões de KPI**: Faturamento Total, Lucro Total, Total de Pedidos, Ticket Médio e Margem Média (calculados dinamicamente).
   - **Gráfico de Linha**: Evolução Mensal de Faturamento vs. Lucro (Jan–Dez).
   - **Gráfico de Colunas**: Faturamento por Categoria de Produto.
   - **Gráfico de Rosca**: Participação de Vendas por Região do Brasil.
   - **Gráfico de Barras**: Desempenho de Faturamento por Vendedor.

2. **`Resumo_Analitico`**
   - Tabelas consolidadas utilizando fórmulas nativas do Excel (`SUMIFS`, `COUNTIF`, `AVERAGE`, `IF`) que alimentam os gráficos do Dashboard.
   - Visões por **Mês**, **Categoria**, **Região** e **Vendedor**.

3. **`Dados_Vendas`**
   - Base com **150 registros** de pedidos simulados para o ano de 2025, formatada como Tabela do Excel (`TabelaVendas`).
   - Colunas: `ID_Pedido`, `Data`, `Mês`, `Região`, `Estado`, `Categoria`, `Produto`, `Vendedor`, `Quantidade`, `Preço_Unitário`, `Faturamento_Total`, `Custo_Total`, `Lucro`, `Margem_%` e `Canal_Venda`.

## Como Reproduzir

1. Clone este repositório:
   ```bash
   git clone <url-do-seu-repositorio>
   cd dashboard-vendas-excel
   ```
2. Instale a dependência `openpyxl` (caso deseje regerar o arquivo):
   ```bash
   pip install openpyxl
   ```
3. Execute o script gerador:
   ```bash
   python3 gerar_dashboard.py
   ```
4. Abra o arquivo `dashboard_vendas.xlsx` no Microsoft Excel ou LibreOffice Calc.
