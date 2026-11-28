<p align="center">
  <img src="imagens/Capa-projeto.png" width="100%">
</p>

# Estudo-de-caso--Modelagem-e-Limpeza-de-Dados-no-Power-BI
 # Modelagem de Dados no Power BI: Do Caos ao Star Schema

Estudo prático e guia completo de implementação baseado no projeto do canal **Data with Baraa** ([Assistir no YouTube](https://youtu.be/0A2k62YEbfI?si=zk701YNH5W5moI0w)), documentando a transformação de 23 tabelas brutas e desorganizadas em um modelo dimensional saudável (**Star Schema / Galaxy**) utilizando **Power Query** e **DAX**.

---

## Sumário

- [1. Visão Geral](#1-visão-geral)
- [2. Regras que Guiam o Projeto](#2-regras-que-guiam-o-projeto)
- [3. As Quatro Fases](#3-as-quatro-fases)
- [4. Passo a Passo da Implementação](#4-passo-a-passo-da-implementação)
  - [Fase 1: Preparação](#fase-1-preparação)
  - [Fase 2: Dimensões](#fase-2-dimensões)
  - [Fase 3: Fatos](#fase-3-fatos)
  - [Fase 4: Acabamento, DAX, RLS e Validação](#fase-4-acabamento-dax-rls-e-validação)
- [5. Conceitos Aplicados](#5-conceitos-aplicados)
- [6. Complementos e Cuidados Técnicos](#6-complementos-e-cuidados-técnicos)
- [7. Armadilhas Evitadas no Projeto](#7-armadilhas-evitadas-no-projeto)
- [8. Checklist Reutilizável de Modelagem](#8-checklist-reutilizável-de-modelagem)
- [9. Referências](#9-referências)

---

## 1. Visão Geral

O projeto parte de um conjunto de dados "pesadelo": **23 tabelas** importadas diretamente das fontes, com relacionamentos muitos-para-muitos (`*:*`), filtros bidirecionais, tabelas duplicadas, cabeçalhos incorretos, colunas de lixo técnico e informações repetidas em múltiplas tabelas.

O contexto de negócio é **B2B e global** (clientes corporativos distribuídos em regiões como América do Norte, Europa e Ásia), abrangendo:
- **Entidades principais:** Clientes, produtos, geografia e campanhas.
- **Eventos / processos:** Pedidos, faturas, pagamentos, envios, estoque, metas e desempenho de campanhas.

> **Tese central:** Relatórios lentos e números incorretos quase sempre vêm de um modelo ruim por baixo, e não de um dashboard mal feito. Pular a modelagem para construir visuais diretamente gera retrabalho e quebra a confiança dos usuários nos números.

<p align="center">
  <strong>Relacionamentos criados automaticamente</strong>
</p>

<p align="center">
  <img src="imagens/Relacionamentos%20criados%20automaticamente.png" width="850">
</p>

---

## 2. Regras que Guiam o Projeto

1. **Construir um Star Schema:** Tabela fato no centro, cercada por dimensões. Nunca conectar fatos diretamente entre si; elas se relacionam por meio de dimensões compartilhadas.
2. **Entender o grão antes de mexer:** Para cada tabela, definir explicitamente o que uma única linha representa antes de realizar qualquer transformação ou junção.
3. **Toda coluna precisa merecer seu lugar:** Remover tudo o que não serve para análise (hash keys, IDs técnicos de sistema de origem, descrições longas, notas, colunas legadas ou vazias) para economizar memória, acelerar atualizações e evitar poluição visual na criação de relatórios.
4. **Proteger os números:** Definir uma medida principal de referência (neste projeto, o total de `line_total` em vendas), registrar seu valor exato e conferi-lo a cada alteração. Se o total mudar inesperadamente, algo quebrou.
5. **Padrões definidos antes de começar e seguidos até o fim:**
   - **Idioma único:** Inglês em todo o modelo.
   - **Padrão de escrita:** `snake_case` (tudo minúsculo, separado por underline) para tabelas e colunas.
   - **Prefixos de tabela:** `fact_` para fatos e `dim_` para dimensões.
   - **Sufixos de chaves:** `_key` para chaves substitutas criadas no modelo e `_id` para chaves vindas da origem.
   - **Nomes e valores amigáveis:** Sem códigos crípticos nos relatórios; valores de texto padronizados com a primeira letra de cada palavra maiúscula (*Capitalize Each Word*).
   - **Datas:** Um único formato de data aplicado em todo o modelo.

---

## 3. As Quatro Fases

1. **Preparação:** Explorar as tabelas brutas, classificar entidades/eventos e organizar o Power Query.
2. **Dimensões:** Construir cada dimensão em ciclo fechado (consolidar tabelas do mesmo assunto, reduzir ao grão da dimensão, polir e desativar carga das originais).
3. **Fatos:** Construir cada tabela fato no grão adequado, buscar chaves nas dimensões, validar a medida protegida a cada etapa e conectar o modelo.
4. **Acabamento:** Revisar padrões, criar a tabela de datas (`dim_date`), centralizar medidas em DAX, aplicar segurança em nível de linha (RLS) e fazer a validação final.

---

## 4. Passo a Passo da Implementação

### Organização no Power Query

- `1_stage/` — Todas as consultas brutas, intocadas (carga desativada após uso).
- `2_dimensions/` — Dimensões tratadas e prontas para o modelo.
- `3_facts/` — Tabelas fato no grão correto.
- `4_support/` — Tabelas auxiliares (ex.: segurança RLS).

### Fase 1: Preparação
- **Exploração inicial:** Inspeção tabela por tabela na visão de dados para compreender o domínio de negócio, identificar entidades (dimensões), eventos (fatos), tabelas de apoio e lixo evidente.
- **Classificação inicial:**
  - *Dimensões óbvias:* Clientes e produtos.
  - *Fatos / eventos:* Pedidos, faturas, pagamentos, envios, estoque, campanhas e metas de vendas.
  - *Apoio:* Tabela de segurança para RLS.
  - *Lixo evidente:* Tabela de uma única coluna com IDs e cópia idêntica de envios chamada `Sheet1`.
- **Regra de trabalho no Power Query:** Nunca alterar diretamente as consultas brutas em `1_stage`; criar sempre uma **Reference** para trabalhar nas pastas `2_dimensions`, `3_facts` e `4_support`.

### Fase 2: Dimensões

#### `dim_customer` (6 tabelas consolidadas em 1)
- **Base:** Criada via *Reference* da tabela mestre de clientes. Filtrada a última linha (`ID 999`, registro de teste), restando **60 clientes** como referência base para controle de duplicidade.
- **Contatos do cliente:** Como cada cliente possuía vários contatos (grão diferente), um *merge* direto multiplicaria as linhas. Entre agregar contatos, criar dimensão separada ou manter apenas o contato principal, optou-se por filtrar `is_primary` (1 contato por cliente) e remover a coluna `is_primary` em seguida.
- **Detalhes do usuário:** Mesclado com dados de limite de crédito e telefone (mesmo grão). Resolvido conflito de nomenclatura (`user` vs. `customer`) adotando `customer` por consistência com o restante do modelo.
- **Endereços, cidades e regiões:** Incorporados diretamente em `dim_customer` (evitando estrutura *snowflake*). Antes de cada *merge*, verificou-se a cardinalidade para garantir relação `1:1` ou `1:N` com lado "um" na tabela consultada. A tabela de cidades exigiu *Use First Row as Headers*, enquanto a tabela de regiões foi descartada por conter apenas o nome da região, já presente em cidades.
- **Limpeza e validação:** Remoção de colunas técnicas (`address_id`, `account_manager`, hash keys, `source_id`), padronização em `snake_case`, remoção de prefixos herdados e desativação da carga das 6 tabelas originais. Validação via *Group By* na chave com contagem de linhas (todas iguais a `1`).

#### `dim_product` (2 tabelas consolidadas em 1)
- **Base e chave substituta:** Base de 60 produtos (após remoção de registro de teste). Como havia apenas `product_code` como chave de negócio, foi criada uma chave substituta `product_key` via coluna de índice iniciando em `1`.
- **Categorias e subcategorias:** Promoção de cabeçalho e divisão da coluna `categoria|subcategoria` pelo delimitador pipe (`|`). Padronização de texto (*Capitalize Each Word*) antes do *merge* para evitar falhas por diferença de caixa (`Audio` vs. `audio`).
- **Correção de duplicidade oculta:** Durante a construção de `fact_sales`, o *lookup* por nome de produto inflou o total de vendas. Investigando `dim_product`, descobriu-se que dois produtos apareciam duplicados com códigos diferentes (um completo e outro com marca, preço e fornecedor nulos). O problema foi corrigido filtrando as linhas inválidas na dimensão e revalidando com *Group By*.

### Fase 3: Fatos

#### `fact_sales` (Pedidos + Linhas de Pedido)
1. **Consolidação de cabeçalhos:** *Append* das tabelas de pedidos de 2025 e 2026 após remover colunas exclusivas de um ano (referência legada), uma coluna totalmente vazia (mensagem de presente) e notas longas.
2. **Dimensão lixo (`dim_order_flags`):** Combinação de canal do pedido, status e prioridade em uma única tabela de combinações únicas (14 linhas) com chave substituta `flag_key`. Os códigos numéricos de canal foram traduzidos via *Enter Data* (`10` = Online Store, `20` = Retail Partner, `30` = Wholesale, `40` = Field Sales).
3. **Base e medida protegida:** `fact_sales` criada como *Reference* das linhas de pedido (grão mais fino, seguindo a regra *Header/Detail*). O total de `line_total` foi fixado em um cartão como medida protegida.
4. **Lookups e validação:** *Left join* com o cabeçalho por `order_id` e *lookups* para obter `customer_id`, `product_key` e `flag_key`, conferindo o valor da medida protegida a cada etapa.
5. **Limpeza e geografia (*Role-Playing*):** Remoção de nomes usados apenas para *lookup*, cidade/região do cliente (mantidos apenas em `dim_customer` como fonte única da verdade) e totais pré-agregados herdados do cabeçalho. Criação de `dim_geo` a partir de cidades (`geo_key`) e geração de duas chaves na fato: `ship_to_city_key` (relação ativa) e `bill_to_city_key` (relação inativa).

#### `fact_inventory` (Estoque)
- Promoção da primeira linha como cabeçalho e aplicação de **Unpivot** nas colunas mensais para transformar o formato matricial em tabular (`product_key`, `month`, `units`). Conectada exclusivamente a `dim_product`.

#### `dim_campaign`, `fact_campaign_spend` e `fact_promotion_coverage`
- Separação entre atributos estáticos da campanha (`dim_campaign` com 6 campanhas e `campaign_key`) e eventos diários de mídia (`fact_campaign_spend` com impressões, cliques e gasto).
- Na tabela de SKUs por campanha, divisão dos códigos separados por vírgula em linhas (*Split Columns -> into Rows*), limpeza de espaços (*Trim*) e *lookup* de `campaign_key` e `product_key`, gerando a *factless fact* `fact_promotion_coverage`.

#### `fact_order_process` (*Accumulating Snapshot*)
- Consolidada em uma linha por pedido (`order_id`, `customer_id`) contendo as datas de cada marco do fluxo operacional (pedido, envio, entrega, fatura e pagamento) por meio de *merges* sucessivos, permitindo análises de *lead time* e ciclo financeiro.

#### Descarte e tabelas restantes
- `Sheet1` e tabela de coluna única: removidas fisicamente.
- Taxas de câmbio: carga desativada por não haver vínculo analítico necessário no modelo.
- Metas de vendas: transformadas em `fact_sales_targets` (`date` e `target_revenue`).
- Segurança: movida para `4_support`.

### Fase 4: Acabamento, DAX, RLS e Validação

1. **Padronização e resumo:** Revisão final de nomenclatura, formato único de data e configuração de **"Não resumir"** em colunas numéricas que não devem ser somadas (como chaves).
2. **Tabela de datas (`dim_date`):** Criada com `CALENDARAUTO()` (cobrindo de 01/01/2025 a 31/12/2026) e colunas derivadas (`YEAR`, `MONTH`). Conectada às fatos com datas relevantes para permitir análises comparativas no tempo.
3. **Tabela dedicada de medidas (`_measures`):**
   - `total_sales`: `SUM` de `line_total`
   - `total_orders`: `DISTINCTCOUNT` de `order_id`
   - `total_active_customers`: contagem distinta de clientes na fato
   - `total_customers`: contagem de clientes na dimensão
   - `average_order_to_pay`: média de dias entre data do pedido e data do pagamento (`DATEDIFF`)
4. **Segurança em Nível de Linha (RLS):** Aplicada em `dim_customer` (por filtrar simultaneamente `fact_sales` e `fact_order_process`), criando a função `regional access` com expressão DAX baseada em `USERPRINCIPALNAME()` comparada à tabela `security`. Validada via recurso **Exibir como** (*View as*).
5. **Validação final:** Conferência dos totais protegidos e comportamento de filtros em nível de relatório.

#### Estrutura do Modelo Final

| Categoria | Tabelas |
| :--- | :--- |
| **Dimensões** | `dim_customer`, `dim_product`, `dim_geo`, `dim_order_flags`, `dim_campaign`, `dim_date` |
| **Fatos** | `fact_sales`, `fact_inventory`, `fact_campaign_spend`, `fact_promotion_coverage`, `fact_order_process`, `fact_sales_targets` |
| **Suporte / Medidas** | `security`, `_measures` |

<p align="center">
  <strong>Modelo Dimensional Final — Star Schema</strong>
</p>

<p align="center">
  <img src="imagens/Star-Schema%20com%20dados%20tratados.png" width="850">
</p>

---

## 5. Conceitos Aplicados

- **Grão (Granularity):** Definição exata do que cada linha representa. Juntar tabelas com grãos diferentes gera multiplicação de linhas (*fan-out*) e distorce cálculos.
- **Fato vs. Dimensão:** Definidos pelo papel no modelo, e não pelo tipo de dado. Fatos registram eventos mensuráveis e crescem rapidamente; dimensões descrevem contexto (*quem, o quê, onde, quando*) e mudam com menos frequência.
- **Star Schema vs. Snowflake:** O modelo em estrela mantém dimensões achatadas ligadas diretamente às fatos, simplificando o DAX e melhorando a legibilidade e performance no Power BI.
- **Constelação de Fatos (Galaxy):** Múltiplas tabelas fato conectadas por meio de dimensões conformadas (`dim_customer`, `dim_product`, `dim_date`).
- **Chave Natural vs. Chave Substituta:** Chaves naturais vêm da origem (`_id` / códigos de negócio); chaves substitutas (`_key`) são criadas no modelo para garantir integridade relacional e melhor compressão.
- **Lookup (Consulta de Chave):** Uso de *left join* para trazer apenas a chave da dimensão para a fato, descartando em seguida os campos textuais usados na junção.
- **Header / Detail:** Quando há cabeçalho e itens, a fato é construída no nível dos itens (detalhe) e recebe contexto e chaves do cabeçalho.
- **Dimensão Lixo (*Junk Dimension*):** Agrupa flags e atributos de baixa cardinalidade sem relação entre si em uma única dimensão com chave própria.
- **Dimensão de Papel Múltiplo (*Role-Playing*):** Mesma dimensão conectada múltiplas vezes à mesma fato em papéis diferentes (uma relação ativa e as demais inativas acionadas por `USERELATIONSHIP` em DAX).
- **Fato sem Fatos (*Factless Fact*):** Tabela fato composta apenas por chaves (e eventuais datas), sem métricas numéricas, usada para registrar associações ou cobertura.
- **Snapshot Acumulativo (*Accumulating Snapshot*):** Uma linha por processo com colunas de data para cada marco, ideal para medir tempos de ciclo entre etapas.
- **Unpivot:** Transformação de colunas em linhas para converter planilhas matriciais em tabelas normalizadas para modelagem.
- **Fonte Única da Verdade:** Cada atributo descritivo reside apenas em sua dimensão correspondente, evitando redundância na fato e divergência de valores pré-agregados.

---

## 6. Complementos e Cuidados Técnicos

- **Estabilidade de chaves por índice:** Índices gerados no Power Query são recalculados a cada atualização; em arquiteturas de Data Warehouse ou cenários com atualização incremental, chaves substitutas devem ser persistidas na camada de armazenamento.
- **Fragilidade de joins por texto:** Junções baseadas em texto dependem de capitalização, espaços e unicidade; sempre que possível, priorize chaves numéricas ou códigos únicos da origem.
- **Histórico de dimensões (SCD):** O modelo atual aplica sobrescrita do estado atual (*Slowly Changing Dimension Tipo 1*). Caso seja necessário preservar histórico de mudanças (ex.: troca de região de um cliente), deve-se adotar *SCD Tipo 2*.
- **Semi-aditividade do estoque:** `fact_inventory` funciona como *snapshot* periódico; pode ser somada entre produtos, mas não deve ser somada ao longo de vários meses (utilizar último saldo ou média no período).
- **Diferença de grão entre fatos:** Metas (`fact_sales_targets`) são mensais enquanto vendas (`fact_sales`) são diárias, exigindo alinhamento visual ou medidas específicas ao comparar os dois indicadores.
- **Configuração de `dim_date` e RLS:** Marcar `dim_date` oficialmente como tabela de datas no Power BI para habilitar inteligência de tempo; no Power BI Service, lembrar que permissões de edição no *workspace* sobrepõem regras de RLS.

---

## 7. Armadilhas Evitadas no Projeto

- Realizar *merge* sem validar o grão (multiplicação de clientes pelos contatos).
- Usar *inner join* e perder registros válidos sem correspondência na tabela auxiliar.
- Falhas de junção por diferenças de maiúsculas/minúsculas ou espaços residuais após divisão de texto.
- Duplicatas ocultas na dimensão inflando métricas na tabela fato.
- Cabeçalhos promovidos incorretamente ou prefixos residuais de etapas de *merge*.
- Duplicação de atributos descritivos (como cidade do cliente) na tabela fato.
- Manutenção de valores pré-agregados herdados do cabeçalho.
- Relacionamentos diretos entre tabelas fato ou uso de filtros bidirecionais.
- Criação de relacionamentos inativos desnecessários com `dim_date` sem demanda analítica.
- Aplicação forçada de RLS em todas as tabelas quebrando o grão do modelo.

---

## 8. Checklist Reutilizável de Modelagem

- [ ] **1.** Explorar as tabelas brutas e mapear negócio, entidades, fatos, dimensões e descartes.
- [ ] **2.** Organizar pastas no Power Query (`stage`, `dimensions`, `facts`, `support`) e definir padrões de nomenclatura.
- [ ] **3.** Definir explicitamente o grão de cada tabela antes de transformar.
- [ ] **4.** Escolher a medida protegida e registrar seu total inicial.
- [ ] **5.** Construir cada dimensão, resolver conflitos de grão, validar unicidade da chave (*Group By* + contagem) e criar chave substituta se necessário.
- [ ] **6.** Construir cada fato a partir do menor grão, realizar *lookups* com *left join* e conferir o total protegido após cada junção.
- [ ] **7.** Remover colunas desnecessárias e padronizar nomes, valores, datas e opções de resumo.
- [ ] **8.** Desativar a carga das consultas brutas/auxiliares já absorvidas.
- [ ] **9.** Conectar o modelo com relacionamentos `1:N`, filtro único da dimensão para a fato e sem ligação direta entre fatos.
- [ ] **10.** Criar `dim_date`, centralizar medidas em DAX e configurar RLS conforme requisito.
- [ ] **11.** Validar totais e filtros no relatório e documentar o guia de uso.

---

## 9. Referências

- **Data with Baraa:** *Power BI Data Modeling Project: Chaos to Star Schema* ([YouTube](https://youtu.be/0A2k62YEbfI?si=zk701YNH5W5moI0w))
- **Kimball, R.; Ross, M.:** *The Data Warehouse Toolkit: The Definitive Guide to Dimensional Modeling*
- **Microsoft Learn:** Documentação oficial sobre *Star Schema*, *Date Tables* e *Row-Level Security (RLS)* no Power BI
