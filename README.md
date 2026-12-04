# Dashboard de Vendas no Excel — Xbox Game Pass

Projeto desenvolvido para o desafio de criação de um **Dashboard de Vendas no Excel**, utilizando a estrutura de 4 camadas (`Assets`, `Bases`, `Cálculos` e `Dashboard`) aplicada a dados de assinaturas do **Xbox Game Pass**.

## Estrutura do Projeto

- `dashboard_vendas.xlsx`: Arquivo Excel concluído com o dashboard executivo, cálculos dinâmicos e base de dados.
- `gerar_dashboard.py`: Script em Python (`openpyxl`) para reproduzir a planilha.
- `README.md`: Documentação do projeto.

## Estrutura da Planilha (`dashboard_vendas.xlsx`)

1. **`Dashboard`**
   - **Cartões de KPI**: Total de Assinantes, Receita de Assinaturas, Ticket Médio, Taxa de Auto-Renewal e Adesão ao EA Play.
   - **Gráficos**: Receita por Plano (Colunas), Assinantes por Tipo de Assinatura (Barras), Renovação Automática (Rosca) e Adesão ao EA Play Season Pass (Pizza).
2. **`Cálculos`**
   - Tabelas dinâmicas com fórmulas (`SUMIFS`, `COUNTIF`) respondendo às perguntas de negócio que alimentam os gráficos.
3. **`Bases`**
   - Base de dados com 295 registros de assinaturas (`TabelaAssinaturas`).
4. **`Assets`**
   - Paleta de cores oficial do projeto (`#107C10`, `#9BC848`, `#1E293B`, `#F4F6F9`, `#FFFFFF`).

## Como Reproduzir

```bash
pip install openpyxl
python3 gerar_dashboard.py
```
