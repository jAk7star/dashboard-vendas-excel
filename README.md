# Dashboard de Vendas — Xbox Game Pass (Excel)

Este repositório reúne a entrega do desafio de criação de um **Dashboard de Vendas no Excel**, usando como base dados de assinaturas do **Xbox Game Pass**.

A ideia principal aqui não foi só montar gráficos bonitos, mas estruturar a planilha como uma **fonte de dados confiável e consultável** — aplicando na prática conceitos que também uso em projetos de **RAG (Retrieval-Augmented Generation)**: separação clara entre dado bruto, camada de transformação/cálculo e camada de visualização.

## Por que essa estrutura importa (visão de dados & RAG)

Quem trabalha com **RAG** sabe que a qualidade da resposta de um modelo depende diretamente de como os dados estão organizados na origem. Planilhas bagunçadas, com fórmulas misturadas no meio dos dados brutos ou sem padronização, geram ruído e alucinação quando precisam ser indexadas ou consultadas.

Por isso, o arquivo `dashboard_vendas.xlsx` foi dividido em **4 abas bem definidas**:

1. **`Bases`**: Apenas os dados brutos (295 registros de assinaturas), formatados como Tabela do Excel (`TabelaAssinaturas`). Nenhuma lógica visual fica aqui.
2. **`Cálculos`**: A camada intermediária de agregação. Aqui ficam as perguntas de negócio respondidas com fórmulas nativas (`SUMIFS`, `COUNTIF`), funcionando como uma camada semântica limpa que alimenta o painel.
3. **`Dashboard`**: A interface final de leitura executiva, com 5 KPIs principais (Total de Assinantes, Receita, Ticket Médio, Taxa de Auto-Renewal e Adesão ao EA Play) e 4 gráficos comparativos.
4. **`Assets`**: Padronização visual e paleta de cores (`#107C10`, `#9BC848`, `#1E293B`, `#F4F6F9`, `#FFFFFF`).

Essa separação facilita tanto a leitura humana quanto uma eventual extração automatizada (via Python, Power BI ou pipelines de ingestão para bancos vetoriais/RAG).

## O que tem no repositório

- `dashboard_vendas.xlsx`: Planilha final pronta para uso.
- `gerar_dashboard.py`: Script em Python (`openpyxl`) que gera a planilha do zero a partir da base de referência, garantindo reprodutibilidade.
- `README.md`: Este guia.

## Como reproduzir

Se quiser rodar o script localmente para gerar ou adaptar a planilha:

```bash
git clone https://github.com/jAk7star/dashboard-vendas-excel.git
cd dashboard-vendas-excel
pip install openpyxl
python3 gerar_dashboard.py
```

Depois é só abrir o `dashboard_vendas.xlsx` no Excel ou LibreOffice Calc.
