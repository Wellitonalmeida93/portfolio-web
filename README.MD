# DRE Gerencial, Margem & Fluxo de Caixa (PostgreSQL + Excel VBA)

Painel executivo desenvolvido para acompanhamento financeiro consolidado e por filial, integrando banco de dados em nuvem (**PostgreSQL / NeonDB**), ETL via **Power Query**, modelagem analítica e automação em **Excel VBA**.

![Dashboard DRE Gerencial](assets/dre-gerencial-excel.png)

## Arquitetura da Solução

1. **Camada de Dados (PostgreSQL / NeonDB)**
   - Modelagem relacional no schema `financeiro` composta pelas tabelas fato `f_lancamentos` e `f_contas_receber` e pela dimensão `d_plano_contas`.
   - Criação de role dedicada apenas de leitura (`excel_user`) para consumo seguro pelo Excel.
   - Disponibilização de três views analíticas prontas para consumo:
     - `vw_dre_gerencial`: estrutura hierárquica da DRE por cenário (*Realizado* vs. *Orçado*), ano, mês e filial.
     - `vw_kpis_mensais`: consolidação mensal de Receita Líquida, Lucro Bruto, EBITDA e margens operacionais.
     - `vw_aging_receber`: classificação dos títulos em aberto por faixas de vencimento (*A Vencer*, *1 a 30*, *31 a 60*, *61 a 90* e *Acima de 90 dias*).

2. **ETL e Motor Analítico (Power Query & Tabelas Dinâmicas)**
   - Conexão direta às views do PostgreSQL com tipagem automática e atualização sob demanda.
   - Tabelas dinâmicas sincronizadas via segmentações de dados (**Mês**, **Ano** e **Filial**).

3. **Visualização Executiva e Automação (Excel & VBA)**
   - **KPI Cards:** Receita Líquida, Margem Bruta (%), EBITDA, Lucro Líquido e Inadimplência (%).
   - **Gráfico de Cascata (Waterfall):** decomposição completa da Receita Bruta até o Lucro Líquido com subtotais dinâmicos.
   - **Orçado vs. Realizado:** acompanhamento mensal de aderência orçamentária.
   - **Aging de Contas a Receber:** distribuição financeira do risco de crédito.
   - **Macros VBA:** botões integrados no cabeçalho para atualização completa das conexões (`ThisWorkbook.RefreshAll`) e limpeza rápida de todos os filtros ativos.

## Estrutura do Repositório

```text
├── assets/
│   └── dre-gerencial-excel.png     # Captura do painel principal
├── sql/
│   ├── 01_schema_tabelas.sql       # DDL das tabelas fato e dimensão
│   └── 02_views_analiticas.sql     # Views gerenciais consumidas pelo Excel
├── DRE_Gerencial_Dashboard.xlsm    # Arquivo Excel com Power Query e macros VBA
└── README.md
