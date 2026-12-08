# Billing Assurance – Documentação Técnica Completa (Power Query M + DAX)

> **Escopo:** modelo Power BI "Pré-Analysis Services – Visão Geral do Agendamento" (Trizy × JDE × Controle de Pré-Análise)
> **Versão:** v4.1 – 27/11/2026 (nova ponte `brg_Agend_Pedido` para exibir campos da JDE por agendamento; revisão documental da Cobertura Real; base técnica v3.2 de 25/11/2026). Inclui a camada M (pós-correção de envasado, pasta mãe do Controle e `fJDE_Pedidos`) e a camada DAX reformada (todas as medidas do funil sobre a `cst_KPIs`)
> **Responsável:** Matheus Andreazzi – O2C / Billing LATAM
> **Status:** M e DAX rodando; todos os visuais reconciliados (cards, trações, cascata, gráfico diário, tabela por unidade e Leitura Executiva). Campos da JDE por agendamento via `brg_Agend_Pedido` (§13A), validada em 27/11. Pendências abertas: A4, A6, A7, A8 (§33)

---

## Sumário

**Parte I – Camada de dados (Power Query M)**

1. [Visão geral e objetivo](#1-visão-geral-e-objetivo)
2. [Arquitetura e linhagem M](#2-arquitetura-e-linhagem-m)
3. [Inventário de consultas](#3-inventário-de-consultas)
4. [Parâmetros de janela](#4-parâmetros-de-janela)
5. [fx_Trizy – ingestão Trizy](#5-fx_trizy--ingestão-trizy)
6. [md_Trizy_Jlh_a_Set](#6-md_trizy_jlh_a_set)
7. [db_JDE_Carteira – ingestão JDE](#7-db_jde_carteira--ingestão-jde)
8. [stg_JDE_Carteira – carteira em aberto](#8-stg_jde_carteira--carteira-em-aberto)
9. [fJDE_Pedidos – carteira com CFOP](#9-fjde_pedidos--carteira-com-cfop)
10. [stg_Agendamentos – regra única de escopo](#10-stg_agendamentos--regra-única-de-escopo)
11. [int_JDE_Trizy_ADMBR – universo aderente](#11-int_jde_trizy_admbr--universo-aderente)
12. [fAtd_Controle – log de atuação](#12-fatd_controle--log-de-atuação)
13. [cst_KPIs – tabela do funil](#13-cst_kpis--tabela-do-funil)
13A. [brg_Agend_Pedido – ponte agendamento × pedido](#13a-brg_agend_pedido--ponte-agendamento--pedido)
14. [O funil consolidado](#14-o-funil-consolidado)
15. [Chaves, tipos e granularidade](#15-chaves-tipos-e-granularidade)
16. [Eliminação bilateral de óleo envasado](#16-eliminação-bilateral-de-óleo-envasado)
17. [Comportamento temporal](#17-comportamento-temporal)

**Parte II – Camada semântica (DAX)**

18. [Princípios da reforma DAX](#18-princípios-da-reforma-dax)
19. [Arquitetura do modelo semântico](#19-arquitetura-do-modelo-semântico)
20. [Grafo de dependência das medidas](#20-grafo-de-dependência-das-medidas)
21. [Colunas calculadas](#21-colunas-calculadas)
22. [Tabelas auxiliares](#22-tabelas-auxiliares)
23. [Medidas de volume](#23-medidas-de-volume)
24. [Medidas percentuais](#24-medidas-percentuais)
25. [Cobertura Prevista e Cobertura Real](#25-cobertura-prevista-e-cobertura-real)
26. [Gráfico de cascata](#26-gráfico-de-cascata)
27. [Identidades matemáticas e reconciliação](#27-identidades-matemáticas-e-reconciliação)
28. [Mapa visual × medida](#28-mapa-visual--medida)
29. [Comportamento por contexto de filtro](#29-comportamento-por-contexto-de-filtro)
30. [Histórico da reforma DAX (antes × depois)](#30-histórico-da-reforma-dax-antes--depois)
30A. [Medidas de tração](#30a-medidas-de-tração)
30B. [Leitura Executiva](#30b-leitura-executiva)

**Parte III – Governança**

31. [Limitações conhecidas e riscos aceitos](#31-limitações-conhecidas-e-riscos-aceitos)
32. [Histórico de alterações](#32-histórico-de-alterações)
33. [Pendências abertas](#33-pendências-abertas)
34. [Checklist de validação pós-refresh](#34-checklist-de-validação-pós-refresh)
35. [Guia de manutenção](#35-guia-de-manutenção)
36. [Glossário](#36-glossário)

---

# PARTE I – CAMADA DE DADOS (POWER QUERY M)

> **Escopo desta revisão:** a Cobertura Real já usa a Controle no Power BI, conforme confirmado pelo responsável. Este documento atualiza a regra de negócio, sem alterar o modelo. O código exato da medida publicada não foi conferido nesta revisão. Os resultados de 25/11 permanecem históricos e não foram recalculados.

## 1. Visão geral e objetivo

O modelo mede **quanto do volume de agendamentos de carregamento (Trizy) está no escopo da pré-análise, quanto é elegível (aderente) e quanto foi efetivamente tratado pelo time de Billing Assurance** antes do embarque, além de **quanto do universo aderente já consta no Controle de Pré-Análise** (Cobertura Real). A Cobertura Prevista continua referenciada ao go-live planejado.

| Fonte | O que representa | Natureza temporal |
|---|---|---|
| **Trizy** (Excel em SharePoint) | Agendamentos de caminhões por terminal | Janela móvel de 30 dias |
| **JDE Carteira** (Dataflow) | Pedidos de venda em aberto | **Foto do momento** do refresh do dataflow |
| **Controle de Pré-Análise** (Excel, aba Log) | Atuações dos analistas por agendamento/pedido | Histórico acumulado (todas as subpastas) |
| **db_JDE_CFOP** | CFOP por pedido | Complementar (`fJDE_Pedidos`) |
| **GoLive_Projeto / GoLive_Trizy** | Datas de go-live planejadas e efetivas por terminal | Cadastro |

A M entrega a tabela **`cst_KPIs`** com **1 linha por agendamento** e colunas de ID condicionais (BASE, APTO, ADERENTE, EFICIENTE). Os indicadores contam agendamentos distintos. A Cobertura Real usa a presença do ID no Log, não o status da análise.

---

## 2. Arquitetura e linhagem M

```mermaid {preview="true"}
flowchart TD
    P1[p_DataLimite<br/>hoje-30 BRT] --> STG
    P2[p_DataHistorico<br/>hoje-30 BRT] --> MD
    SP1[(SharePoint<br/>P2C Data Intelligence/Trizy)] --> FX[fx_Trizy<br/>função]
    FX --> STG[stg_Agendamentos]
    FX -.mesma função.-> MD[md_Trizy_Jlh_a_Set]
    DF[(Dataflow<br/>JDE_Carteira)] --> DB[db_JDE_Carteira]
    DB --> SJDE[stg_JDE_Carteira]
    SJDE --> STG
    SJDE --> FJP[fJDE_Pedidos]
    CF[(db_JDE_CFOP)] --> FJP
    STG --> INT[int_JDE_Trizy_ADMBR]
    SP2[(SharePoint<br/>Controle Pre Analise/*)] --> ATD[fAtd_Controle]
    STG --> CST[cst_KPIs]
    INT --> CST
    ATD --> CST
    INT --> BRG[brg_Agend_Pedido]
    FJP --> BRG
```

1. `fx_Trizy` lê, normaliza, tipa, recorta e deduplica os agendamentos.
2. `db_JDE_Carteira` lê a carteira e normaliza o documento do cliente.
3. `stg_JDE_Carteira` aplica as regras de "pedido em aberto" e remove linhas de óleo envasado.
4. `fJDE_Pedidos` consome a carteira e acrescenta o CFOP por pedido.
5. `stg_Agendamentos` aplica a **regra única de escopo** (Trizy × JDE por CPF/CNPJ).
6. `int_JDE_Trizy_ADMBR` é o recorte "dentro do escopo e com documento válido".
7. `fAtd_Controle` empilha todos os logs de atuação.
8. `cst_KPIs` monta o funil por agendamento.
9. `brg_Agend_Pedido` liga cada agendamento aderente às linhas de pedido em aberto do mesmo cliente (left join), para exibir campos da JDE sem perder agendamentos.

> Após a reforma DAX, **nenhuma medida do funil usa a `md_Trizy_Jlh_a_Set`**.

---

## 3. Inventário de consultas

| Consulta | Tipo | Grão de saída | Carrega? | Consumidores |
|---|---|---|---|---|
| `p_DataLimite` | Parâmetro | escalar | Não | stg_Agendamentos |
| `p_DataHistorico` | Parâmetro | escalar | Não | md_Trizy_Jlh_a_Set |
| `fx_Trizy` | Função | 1/agendamento | Não | stg, md |
| `md_Trizy_Jlh_a_Set` | Tabela | 1/agendamento | **Avaliar desativar** | Nenhuma medida do funil |
| `db_JDE_Carteira` | Tabela | 1/linha de pedido | Opcional | stg_JDE_Carteira |
| `stg_JDE_Carteira` | Tabela | 1/linha de pedido aberta | Opcional | stg_Agendamentos, fJDE_Pedidos |
| `db_JDE_CFOP` | Tabela | N/pedido | Opcional | fJDE_Pedidos |
| `fJDE_Pedidos` | Tabela | 1/linha de pedido aberta | Sim | Visuais de carteira; `brg_Agend_Pedido` (sem relacionamento no modelo) |
| `stg_Agendamentos` | Tabela | 1/agendamento | Opcional | int, cst_KPIs |
| `int_JDE_Trizy_ADMBR` | Tabela | 1/agendamento aderente | Sim | cst_KPIs, brg_Agend_Pedido |
| `fAtd_Controle` | Tabela | N/agendamento | Sim | cst_KPIs |
| `cst_KPIs` | Tabela | 1/agendamento | Sim | **Todas as medidas do funil** |
| `brg_Agend_Pedido` | Tabela | 1/agendamento aderente × linha de pedido do cliente (mín. 1/aderente) | Sim | Visuais com campos da JDE por agendamento; **nenhuma medida do funil** |

---

## 4. Parâmetros de janela

```powerquery {preview="false"}
let
    Hoje  = Date.From(DateTimeZone.SwitchZone(DateTimeZone.UtcNow(), -3)),
    Fonte = Date.AddDays(Hoje, -30)
in
    Fonte
```

| Elemento | Por quê |
|---|---|
| `DateTimeZone.UtcNow()` | No Service, `LocalNow` devolve UTC; partir de UTC explícito evita ambiguidade |
| `SwitchZone(..., -3)` | Horário de Brasília. Sem isso, entre 21h e 23h59 a "data de hoje" já seria amanhã |
| `Date.From` | Remove a hora |
| `AddDays(-30)` | Janela móvel de 30 dias |

**Exemplo em 25/11/2026:** `data_criacao >= 26/10/2026`, sem corte superior (o dia corrente, incompleto, entra). Arquivos Trizy lidos: `Date modified >= 25/10/2026`. É exatamente o período exibido no cabeçalho do dashboard (26/10/2026 a 25/11/2026).

Os dois parâmetros são idênticos; o nome "Jlh_a_Set" é herdado e **não** representa julho–setembro.

---

## 5. `fx_Trizy` – ingestão Trizy

**Assinatura:** `(DataCorte as nullable date) as table`
**Origem:** `SharePoint.Contents(".../sites/RevenueEnablement")` → `Shared Documents/P2C Data Intelligence/Trizy`

### 5.1 Funções auxiliares

**`LimparNomeColuna`** – troca `char 160` por espaço, `Text.Clean` + `Trim`, colapsa espaços múltiplos e renomeia **qualquer coluna iniciada por "3039"** para `3039_agend. cpf / cnpj do dest`. Risco: duas colunas "3039" no mesmo arquivo quebram o refresh.

**`ValidarDocumento`** – saída sempre em um destes formatos:

| Saída | Formato |
|---|---|
| CNPJ válido | 14 dígitos |
| CPF válido | `"000"` + 11 dígitos |
| Inválido | `"Inválido"` |

Passos: texto pt-BR → remove `. / - espaço`, char 160, TAB, LF, CR → só dígitos → candidatos CPF (pad 11) e CNPJ (pad 14) → dígitos verificadores módulo 11 (CPF pesos `10..2`/`11..2`; CNPJ `5,4,3,2,9,8,7,6,5,4,3,2`/`6,5,4,3,2,9,8,7,6,5,4,3,2`) → rejeita dígitos repetidos → desempate CPF×CNPJ por presença de `/` ou mais de 11 dígitos.

**`TransformarArquivo`** – abre o workbook, mantém planilhas visíveis, escolhe a **primeira aba com coluna de destino** (ou a primeira visível), adiciona `Arquivo_Origem`, `Aba_Origem`, `Data_Arquivo` (= `Date modified`).

### 5.2 Pipeline

| # | Passo | Regra |
|---|---|---|
| 1–3 | Arquivos | Excel, sem `~$`, sem ocultos |
| 4 | `ArquivosNoPeriodo` | `Date modified >= DataCorte − 1` |
| 5 | Validação | Erro se nenhum arquivo |
| 6–7 | Transformação | `try` por arquivo; **qualquer falha interrompe o refresh** (política "tudo ou nada") |
| 8–9 | Empilha e valida | Erro se não houver coluna de destino |
| 10 | Tipagem | Só colunas existentes, cultura pt-BR |
| 11 | `NoPeriodo` | `Date.From(data_criacao) >= DataCorte` |
| 12–13 | Descarga | Erro se não houver `contrato_operacao`; remove "Descarga" (nulos mantidos) |
| 14–15 | Dedup | Ordena por `Data_Arquivo` ↓ + Buffer; `Distinct` por `agendamento_id` ⇒ **versão do arquivo mais recente** |
| 16–18 | Documento | Testa colunas de destino em ordem (3039 primeiro); grava `CPF_CNPJ_TRIZY` e `CPF_CNPJ_ORIGEM` |

### 5.3 Garantias
1 linha por `agendamento_id` (Int64); documento normalizado ou "Inválido"; sem descargas.

---

## 6. `md_Trizy_Jlh_a_Set`

```powerquery {preview="false"}
let
    Fonte = fx_Trizy(p_DataHistorico),
    #"Linhas Filtradas" = Table.SelectRows(Fonte, each true)
in
    #"Linhas Filtradas"
```

Mesma função e mesma janela da stg, **sem filtro de escopo**. Era usada pelo `Volume Apto` e pela `Cascata` antigos; **após a reforma DAX não alimenta nenhuma medida do funil**. Se nenhum outro visual a usar, desativar o carregamento elimina a segunda execução da `fx_Trizy`.

---

## 7. `db_JDE_Carteira` – ingestão JDE

Origem: dataflow (`JDE_Carteira`). A `ValidarDoc` é **funcionalmente equivalente** à `ValidarDocumento` (mesmo formato, mesmos DV, mesmo desempate) ⇒ o join Trizy × JDE não falha por formato.

Transformações: divide `COD FABRICA`; tipa pedidos e cliente; `ENTREGA PROMETIDA DATE` → `PLAN EMBARQUE`; `CPF_CNPJ_CARTEIRA = ValidarDoc([CNPJ])` (**cliente/sold-to**); detecta colunas de ship-to (`CPF_CNPJ_SHIPTO`, não usado a jusante); `N. PEDIDO` → `N.PEDIDO`.

---

## 8. `stg_JDE_Carteira` – carteira em aberto

| Regra de inclusão | Implementação |
|---|---|
| Não é código 999 | `CODIGO JDE <> "999"` |
| Tipo válido | `TIPO PEDIDO` ∈ 36 códigos |
| Em aberto | `FAT DATE` vazio **ou** `SALDO_ABERTO > 0` |
| Documento válido | ≠ vazio e ≠ "INVÁLIDO" |
| **Não envasado** | `DES PRODUTO` ∉ `ProdutosEnvasados` |

`SALDO_ABERTO`: nulo ⇒ 0; texto ⇒ pt-BR; falha ⇒ 0. `MOTIVO_INCLUSAO`: "Sem faturamento" / "Faturado com saldo".

**`ProdutosEnvasados`:** OLEO SOJA ABC PET TP 1 · OLEO DE SOJA VITALIV PET · OLEO SOJA CONCORDIA PET TP 1 · OLEO DE SOJA CORCOVADO PET EXP · OLEO SOJA VITALIV EXP PET TP1 · OLEO DE GIRASSOL REFINADO (envasado, SKU descontinuado). Granel **não** está na lista.

A coluna `PRODUTO_EXCLUIDO` **não existe mais**; as linhas envasadas são removidas.

---

## 9. `fJDE_Pedidos` – carteira com CFOP

```powerquery {preview="false"}
let
    ChaveCFOP = "N.PEDIDO",
    Pedidos = Table.TransformColumns(stg_JDE_Carteira,
        {{"N.PEDIDO", each Text.Trim(Text.From(_ ?? "")), type text}}),
    CFOP_Base  = Table.SelectColumns(db_JDE_CFOP, {ChaveCFOP, "SUFIXO-CFOP", "CFOP"}),
    CFOP_Chave = Table.TransformColumns(CFOP_Base, {{ChaveCFOP, each Text.Trim(Text.From(_ ?? "")), type text}}),
    CFOP_Unico = Table.Buffer(Table.RenameColumns(
                    Table.Distinct(CFOP_Chave, {ChaveCFOP}), {{ChaveCFOP, "CFOP_CHAVE"}})),
    ComCFOP = Table.RemoveColumns(
        Table.Join(Pedidos, "N.PEDIDO", CFOP_Unico, "CFOP_CHAVE", JoinKind.LeftOuter),
        {"CFOP_CHAVE"})
in
    ComCFOP
```

Grão igual ao da carteira (join 1:1). Ajuste de 25/11: removido o filtro `not [PRODUTO_EXCLUIDO]`, que quebrava o refresh. Granel passa a aparecer. Pedido com mais de um CFOP fica com um CFOP arbitrário.

**No modelo (desde 27/11):** a `fJDE_Pedidos` **não tem relacionamento** com `cst_KPIs` nem com `int_JDE_Trizy_ADMBR`. A relação antiga `fJDE_Pedidos → int` foi removida: ela fazia os agendamentos sem pedido sumirem dos visuais e impedia ligar a JDE à `cst` (caminhos ambíguos). Campos da JDE por agendamento vêm da `brg_Agend_Pedido` (§13A).

---

## 10. `stg_Agendamentos` – regra única de escopo

| Passo | Coluna | Regra |
|---|---|---|
| `Trizy` | – | `fx_Trizy(p_DataLimite)`, sem descarga |
| `T1` | `TERM_KEY` | `UPPER(TRIM(terminal))` |
| `T2` | `APTO_FLAG` | `TERM_KEY` ∈ `MapaLocal` |
| `T4` | `DOC_OK` | ≠ "" e ≠ "INVÁLIDO" |
| `T5` | `ENVASADO_FLAG` | `contrato_operacao` contém envasado/envazado |
| `JDE_Resumo` | `JDE_QTD_LINHAS_VALIDAS`, `JDE_PRODUTOS` | 1 linha por CNPJ |
| `ComStatus` | `STATUS_ESCOPO` | Árvore abaixo |
| `Final` | `Local` | Sigla via `MapaLocal` |

**`MapaLocal`:** RONDONOPOLIS → RONDO · JOACABA → JOACABA · UBERLANDIA I - 365 → UBER_365 · PORTO FRANCO → PORTO_FRANCO · UBERLANDIA II - AGRO → UBER_AGRO · CAMPO GRANDE → CAMPO GRANDE (todos com prefixo "ADM DO BRASIL").

```mermaid {preview="true"}
flowchart TD
    A[Agendamento] --> B{Terminal no MapaLocal?}
    B -- não --> S1[Fora do escopo - terminal]
    B -- sim --> C{Óleo envasado?}
    C -- sim --> S2[Fora do escopo - óleo envasado]
    C -- não --> D{Documento válido?}
    D -- não --> S3[Fora do escopo - documento]
    D -- sim --> E{CNPJ com linha aberta<br/>na carteira sem envasado?}
    E -- sim --> S4[Localizado na JDE]
    E -- não --> S5[Sem pedido em aberto na JDE]
```

Status mutuamente exclusivos e exaustivos. "Removido por produto" não existe mais. "Localizado" é teste **por cliente** (destinatário Trizy × sold-to JDE), não por pedido nem por planta.

---

## 11. `int_JDE_Trizy_ADMBR` – universo aderente

```powerquery {preview="false"}
let
    Base = Table.SelectRows(stg_Agendamentos, each
        [STATUS_ESCOPO] = "Localizado na JDE" or [STATUS_ESCOPO] = "Sem pedido em aberto na JDE"),
    Renomeada = Table.RenameColumns(Base, {{"STATUS_ESCOPO", "STATUS_MERGE_JDE"}}),
    Final = Table.RemoveColumns(Renomeada, {"TERM_KEY", "APTO_FLAG", "DOC_OK", "ENVASADO_FLAG"})
in
    Final
```

Contém só agendamentos de terminal do projeto, não envasados, com documento válido. 1 linha por agendamento.

---

## 12. `fAtd_Controle` – log de atuação

Lê **todas as subpastas** de `/Controle Pre Analise/`, aba `Log`.

| # | Passo | Regra |
|---|---|---|
| 1 | Arquivos | `.xlsx`, sem `~$`, caminho contém a pasta mãe |
| 2 | `LerLog` | Aba "Log"; colunas por nome (`MissingField.UseNull`); descarta linhas sem agendamento |
| 3 | `Meta` | `ARQUIVO_ORIGEM`, `PASTA_ORIGEM`, `MODIFICADO_EM` |
| 5–6 | Tipos e fallback | Colunas-fórmula vazias ⇒ originais |
| 7–8 | Dedup | Agendamento + Pedido + Data_Cota, mantém o mais recente |
| 9 | `Última análise?` | Mais recente por Agendamento + Pedido |
| 10 | Saída | `Agendamento`, `Situação` |

Grão: **N linhas por agendamento**. Para a Cobertura Real, basta existir pelo menos um registro para o ID do agendamento aderente. Múltiplas linhas, inclusive por pedido, não aumentam o numerador; pedido e situação podem estar em branco.

---

## 13. `cst_KPIs` – tabela do funil

| Passo | O que faz |
|---|---|
| `Base` | Toda a stg + `CHAVE_AG` texto + `FLAG_ENVASADO` |
| `IntChaves` | IDs distintos da int |
| `AtdAgrupado` | 1 linha por agendamento; `Situacao_Billing_Assurance` = situações concatenadas |
| `ATD_CONCLUIDO` | contém concluido/concluído, em andamento, liberado, bloqueio identificado |
| Colunas do funil | APTO, ADERENTE, EFICIENTE (abaixo) |

**Colunas de saída:** `agendamento_id_BASE`, `_APTO`, `_ADERENTE`, `_EFICIENTE`, `data_criacao`, `terminal`, `Local`, `STATUS_ESCOPO`, `FLAG_ENVASADO`, `Situacao_Billing_Assurance`.

> "Pendência" **não** conta como concluído (regra única para M e DAX desde a reforma).

---

## 13A. `brg_Agend_Pedido` – ponte agendamento × pedido

### 13A.1 Problema que resolve

| Sintoma | Causa |
|---|---|
| Visual com campos da `cst`/`int` e da `fJDE_Pedidos` perdia, sem aviso, os agendamentos "Sem pedido em aberto na JDE" | Num visual de tabela, o Power BI só exibe combinações que existem pela relação (efeito de *inner join*). Agendamento sem linha na carteira não tem combinação |
| Erro "caminhos ambíguos entre fJDE_Pedidos e cst_KPIs" ao relacionar a JDE à `cst` | Já existia o caminho `fJDE_Pedidos → int → cst`; uma relação direta criaria o segundo |
| Não há chave 1:1 agendamento ↔ pedido | O vínculo é por **cliente**: destinatário Trizy (`CPF_CNPJ_TRIZY`) × sold-to JDE (`CPF_CNPJ_CARTEIRA`), a mesma regra do "Localizado na JDE" (§10, L1) |

A ponte materializa esse vínculo na M com **left join**: todo agendamento aderente tem pelo menos 1 linha; sem pedido, os campos da JDE ficam em branco.

### 13A.2 Código

```powerquery {preview="false"}
let
    // Campos da fJDE_Pedidos que os visuais precisam
    // (confira a grafia exata no cabeçalho da fJDE_Pedidos)
    ColunasJDE = {
        "N.PEDIDO", "PLAN EMBARQUE", "TIPO PEDIDO", "DES PRODUTO",
        "SALDO_ABERTO", "MOTIVO_INCLUSAO", "CFOP", "SUFIXO-CFOP",
        "CLIFOR CLIENTE", "NOME CLIENTE", "STATUS PEDIDO",
        "TIPO DE FRETE", "VALOR PEDIDO"
    },

    // Para o refresh com mensagem clara se algum nome não existir
    Faltantes = List.Difference(ColunasJDE, Table.ColumnNames(fJDE_Pedidos)),
    Checagem  = if List.IsEmpty(Faltantes) then true
                else error Error.Record("brg_Agend_Pedido",
                     "Colunas não encontradas na fJDE_Pedidos: " & Text.Combine(Faltantes, ", ")),

    // Base = int: só aderentes (terminal do projeto, sem envasado, documento válido)
    Agend = Table.SelectColumns(int_JDE_Trizy_ADMBR, {"agendamento_id", "CPF_CNPJ_TRIZY"}),

    // Carteira em aberto, sem envasado, com CFOP
    JDE = if Checagem then Table.Buffer(Table.SelectColumns(fJDE_Pedidos,
              List.Distinct({"CPF_CNPJ_CARTEIRA"} & ColunasJDE))) else null,

    Join = Table.NestedJoin(Agend, {"CPF_CNPJ_TRIZY"},
                            JDE, {"CPF_CNPJ_CARTEIRA"}, "JDE", JoinKind.LeftOuter),

    Vinculo = Table.AddColumn(Join, "VINCULO_JDE", each
                if Table.RowCount([JDE]) = 0 then "Sem pedido em aberto"
                else "Pedido em aberto do cliente", type text),

    Expandida = Table.ExpandTableColumn(Vinculo, "JDE", ColunasJDE, ColunasJDE),
    Final     = Table.RemoveColumns(Expandida, {"CPF_CNPJ_TRIZY"})
in
    Final
```

| Passo | Por quê |
|---|---|
| `ColunasJDE` | **Único lugar** para incluir/retirar campos da JDE nos visuais |
| `Checagem` | Nome de coluna errado interrompe o refresh com a lista de faltantes, em vez de trazer coluna vazia em silêncio |
| `Agend` a partir da `int` | Herda escopo, envasado Trizy e documento válido; só aderentes buscam pedido |
| `JDE` a partir da `fJDE_Pedidos` | Herda carteira em aberto (999, tipos, saldo), envasado JDE removido e CFOP |
| `Table.Buffer` | Evita reler a carteira a cada linha do join |
| `VINCULO_JDE` pela contagem do join | Não depende de `N.PEDIDO` preenchido |
| Left join | Aderente sem pedido permanece com campos da JDE em branco |

Nenhuma regra de negócio é recriada aqui (regra de ouro 1).

### 13A.3 Relacionamentos

```mermaid {preview="true"}
flowchart LR
    CST[cst_KPIs] -- "1 → * (única)" --> INT[int_JDE_Trizy_ADMBR]
    INT -- "1 → * (única)" --> BRG[brg_Agend_Pedido]
    FJP[fJDE_Pedidos<br/>sem relacionamento]
```

| Relação | Cardinalidade | Direção | Observação |
|---|---|---|---|
| `cst_KPIs[agendamento_id_BASE]` → `int_JDE_Trizy_ADMBR[agendamento_id]` | 1:* (na prática 1:1) | Única | Pré-existente |
| `int_JDE_Trizy_ADMBR[agendamento_id]` → `brg_Agend_Pedido[agendamento_id]` | 1:* | Única | Nova (27/11) |
| `fJDE_Pedidos` ↔ qualquer tabela do funil | – | – | **Não criar** |
| `brg_Agend_Pedido` ↔ `md_Trizy_Jlh_a_Set` | – | – | **Não criar.** Foi criada pela detecção automática e gerou caminho ambíguo; removida |

Caminho único, sempre no mesmo sentido: `cst` filtra `int`, que filtra `brg`. Um visual pode combinar campos das três tabelas.

### 13A.4 Regras de uso

1. Campos da JDE em visuais de agendamento vêm **sempre da `brg`**, nunca da `fJDE_Pedidos`.
2. **Nenhuma medida do funil** usa a `brg` (o grão é agendamento × linha de pedido). Para contar agendamentos nela: `DISTINCTCOUNT(brg_Agend_Pedido[agendamento_id])`.
3. `VALOR PEDIDO` e `SALDO_ABERTO` se repetem para cada agendamento aderente do mesmo cliente: **não somar** na `brg` (usar "Não resumir"). Totais de carteira vêm da `fJDE_Pedidos`.
4. Visual com campos da `brg` mostra só aderentes. Agendamentos fora do escopo, por definição, não buscam pedido.

### 13A.5 Leitura do vínculo

O vínculo é **por cliente**, sem planta e sem data (L1, L26): todas as linhas em aberto do cliente aparecem para cada agendamento aderente dele, inclusive pedidos de outra fábrica ou com `PLAN EMBARQUE` distante. A ponte mostra "pedidos em aberto do cliente", não "o pedido carregado". O pedido efetivamente associado pelo analista existe apenas no `Pedido` do Log (`fAtd_Controle`), para agendamentos já analisados (A8).

---

## 14. O funil consolidado

$$\text{APTO} = \text{APTO\_FLAG} \land \lnot\,\text{FLAG\_ENVASADO}$$

$$\text{ADERENTE} = \text{APTO} \land \text{agendamento} \in \text{int} \;\equiv\; \text{APTO} \land \text{DOC\_OK}$$

$$\text{EFICIENTE} = \text{ADERENTE} \land \text{ATD\_CONCLUIDO}$$

$$\text{EFICIENTE} \subseteq \text{ADERENTE} \subseteq \text{APTO} \subseteq \text{PROJETO} \subseteq \text{BASE}$$

| STATUS_ESCOPO | BASE | PROJETO | APTO | ADERENTE | EFICIENTE |
|---|:-:|:-:|:-:|:-:|:-:|
| Fora do escopo - terminal | ✅ | ❌ | ❌ | ❌ | ❌ |
| Fora do escopo - óleo envasado | ✅ | ✅* | ❌ | ❌ | ❌ |
| Fora do escopo - documento | ✅ | ✅ | ✅ | ❌ | ❌ |
| Localizado na JDE | ✅ | ✅ | ✅ | ✅ | se atuado |
| Sem pedido em aberto na JDE | ✅ | ✅ | ✅ | ✅ | se atuado |

\* Envasado de terminal **fora** do projeto recebe "Fora do escopo - terminal" (terminal é avaliado primeiro) e, portanto, não entra em PROJETO.

---

## 15. Chaves, tipos e granularidade

| Tabela | Chave | Tipo | Grão |
|---|---|---|---|
| fx_Trizy / stg / md / int | `agendamento_id` | Int64 | 1/agendamento |
| cst_KPIs | `agendamento_id_BASE` | Int64 | 1/agendamento |
| stg_JDE_Carteira / fJDE_Pedidos | `N.PEDIDO` (texto) | text | 1/linha de pedido |
| JDE_Resumo (interno) | `CPF_CNPJ_CARTEIRA` | text | 1/CNPJ |
| fAtd_Controle | Agendamento+Pedido+Data_Cota | text, text, date | N/agendamento |
| brg_Agend_Pedido | `agendamento_id` (não único) | Int64 | 1/agendamento aderente × linha de pedido do cliente |

Nenhum join das tabelas do funil multiplica linhas; a `brg_Agend_Pedido` multiplica por construção e fica fora das medidas (§13A.4). Em DAX, `cst_KPIs` é a única tabela de fato do funil; as conversões número ↔ texto deixaram de ser necessárias nas medidas.

---

## 16. Eliminação bilateral de óleo envasado

| Lado | Critério | Efeito |
|---|---|---|
| Trizy | `contrato_operacao` contém envasado/envazado | Status próprio; fora de APTO/ADERENTE/EFICIENTE; barra "Óleo Envasado" na cascata |
| JDE | `DES PRODUTO` ∈ `ProdutosEnvasados` | Linha removida da carteira; não gera "Localizado" |

| Situação | Antes | Depois |
|---|---|---|
| Agendamento envasado | Na int; contado no denominador da Aderência | Fora da int e do denominador |
| Farelo de cliente "só óleo" | Removido por produto | Avaliado normalmente |
| Óleo granel | Podia sair da BASE | Avaliado normalmente |

---

## 17. Comportamento temporal

| Elemento | Natureza | Consequência |
|---|---|---|
| Trizy | Janela móvel hoje−30 | Um dia sai e um dia incompleto entra a cada refresh |
| JDE | Foto do dataflow | "Localizado" ↔ "Sem pedido" pode oscilar (aderência não muda) |
| Log | Histórico | Estável |
| Dia corrente | Incompleto | Eficiência e tração do último ponto tendem a cair |
| Dedup Trizy | `Date modified` | Re-salvar extrato antigo revive versão desatualizada |

---

# PARTE II – CAMADA SEMÂNTICA (DAX)

## 18. Princípios da reforma DAX

A reforma de 25/11 resolveu o problema de **medidas que não batiam entre si** (cards × cascata × tabela × gráfico diário). Os princípios adotados:

| # | Princípio | Por quê |
|---|---|---|
| P1 | **Uma única tabela de fato para o funil: `cst_KPIs`** | Antes, o denominador da Aderência e a Cascata contavam na `md_Trizy_Jlh_a_Set`, com outra regra e outro contexto de filtro |
| P2 | **Regra de negócio na M, contagem no DAX** | APTO/ADERENTE/EFICIENTE já vêm calculados; o DAX só faz `DISTINCTCOUNTNOBLANK` |
| P3 | **Uma única lista de terminais** (`MapaLocal` na M) | A lista estava escrita em 3 lugares (M, `Volume Apto`, `Cascata`) |
| P4 | **Uma única regra de "concluído"** (`ATD_CONCLUIDO` na M) | A cascata aceitava "Pendência" e o card não |
| P5 | **Percentuais compostos de medidas de volume** | Garante que cada % é a razão de duas barras visíveis da cascata |
| P6 | **Sem `ALL` em tabelas de fato** nas medidas de volume | Todas respondem a unidade, período e slicers do mesmo jeito |
| P7 | **Medidas derivadas por subtração**, não recálculo | Os decrementos da cascata fecham por construção |

---

## 19. Arquitetura do modelo semântico

```mermaid {preview="true"}
flowchart LR
    subgraph Fato
        CST[cst_KPIs<br/>1 linha/agendamento]
    end
    subgraph Auxiliares sem relacionamento
        DC[dCascata<br/>7 etapas]
        GP[GoLive_Projeto<br/>Terminal_Trizy, Data Go Live]
        GT[GoLive_Trizy<br/>Terminal_Trizy, Data Go Live]
    end
    subgraph Apoio M
        INT[int_JDE_Trizy_ADMBR]
        ATD[fAtd_Controle]
        FJP[fJDE_Pedidos<br/>sem relacionamento]
        MD[md_Trizy_Jlh_a_Set<br/>sem uso no funil]
        BRG[brg_Agend_Pedido<br/>campos JDE por agendamento]
    end
    CST -- 1 → * --> INT
    INT -- 1 → * --> BRG
    DC -. SELECTEDVALUE .-> CST
    GP -. TREATAS terminal+dia .-> CST
    ATD -. presença por ID para Cobertura Real .-> CST
```

**Como as auxiliares atuam:**

| Tabela | Relacionamento físico | Como filtra a `cst_KPIs` |
|---|---|---|
| `dCascata` | Nenhum | `SELECTEDVALUE(dCascata[Ordem])` escolhe qual medida devolver |
| `GoLive_Projeto` | Nenhum (a confirmar) | `TREATAS` de pares (terminal, dia) dentro da medida |
| `GoLive_Trizy` | Nenhum (a confirmar) | Referência de implantação; não determina a Cobertura Real vigente |
| `int_JDE_Trizy_ADMBR` | `cst` (1) → `int` (*), direção única | Filtrada pela `cst`; não filtra a `cst` |
| `brg_Agend_Pedido` | `int` (1) → `brg` (*), direção única | Filtrada pela `int`; não participa das medidas (§13A) |
| `fJDE_Pedidos` | Nenhum | Só visuais de carteira |

Slicers do cabeçalho (Faixa_Dias_Atuação, Frete, Data_Criação, Unidade) filtram a `cst_KPIs` direta ou indiretamente e, portanto, todas as medidas igualmente.

---

## 20. Grafo de dependência das medidas

```mermaid {preview="true"}
flowchart TD
    subgraph Colunas cst_KPIs
        cB[agendamento_id_BASE]
        cA[agendamento_id_APTO]
        cD[agendamento_id_ADERENTE]
        cE[agendamento_id_EFICIENTE]
        cS[STATUS_ESCOPO]
        cDia[data_dia]
    end

    cB --> VPj[Volume Projeto]
    cS --> VPj
    cB --> VEnv[Volume Envasado]
    cS --> VEnv
    cA --> VAp[Volume Apto]
    cD --> VAd[Volume Aderente]
    cE --> VEf[Volume Eficiente]

    VAp --> VInv[Volume CNPJ Invalido]
    VAd --> VInv
    VAd --> VNA[Volume Nao Analisado]
    VEf --> VNA
    VAd --> VEsc[Volume Escopo]

    VAd --> PAd[% Aderência]
    VAp --> PAd
    VEf --> PEf[% Eficiência]
    VAd --> PEf

    VEsc --> CP[Cobertura Prevista]
    VAd --> CR[Cobertura Real]
    Log[fAtd_Controle: presença por ID] --> VCR[Volume Cobertura Real]
    VAd --> VCR
    VCR --> CR
    cDia --> CP

    VPj --> CAS[Cascata]
    VEnv --> CAS
    VAp --> CAS
    VInv --> CAS
    VAd --> CAS
    VEf --> CAS
    VNA --> CAS

    CAS --> CT[Cascata Total]
    CAS --> CD[Cascata Decremento]
    CAS --> CBs[Cascata Base]
```

**Camadas:**

| Camada | Medidas | Regra |
|---|---|---|
| 1 – Contagem | Projeto, Envasado, Apto, Aderente, Eficiente | `DISTINCTCOUNTNOBLANK` sobre colunas da cst |
| 2 – Derivadas | CNPJ Inválido, Não Analisado, Escopo | Subtração ou alias da camada 1 |
| 3 – Indicadores | % Aderência, % Eficiência, Coberturas | `DIVIDE` de camadas 1–2 |
| 4 – Visual | Cascata, Cascata Total/Decremento/Base | Roteamento por `dCascata` |

---

## 21. Colunas calculadas

### 21.1 `cst_KPIs[data_dia]`

```dax {preview="false"}
data_dia =
DATE (
    YEAR ( cst_KPIs[data_criacao] ),
    MONTH ( cst_KPIs[data_criacao] ),
    DAY ( cst_KPIs[data_criacao] )
)
```

| Aspecto | Detalhe |
|---|---|
| Objetivo | Remover a hora de `data_criacao` (datetime vindo da M) |
| Uso | Eixo do gráfico diário e recorte de criação; comparação com `Data Go Live` apenas para a Cobertura Prevista |
| Equivalente | `INT(cst_KPIs[data_criacao])` formatado como data |
| Fuso | Herda o horário gravado pelo Trizy; o corte de janela da M é em BRT |

### 21.2 Coluna descontinuada

`int_JDE_Trizy_ADMBR[Situacao_Billing_Assurance]` (coluna calculada usada pela cascata antiga) **não é mais referenciada** por nenhuma medida do funil. Pode ser removida se nenhum outro visual depender dela.

---

## 22. Tabelas auxiliares

### 22.1 `dCascata`

```dax {preview="false"}
dCascata =
DATATABLE (
    "Ordem", INTEGER,
    "Etapa", STRING,
    "Tipo", STRING,
    {
        { 1, "Terminais do Projeto", "Total" },
        { 2, "Óleo Envasado", "Decremento" },
        { 3, "Escopo Apto", "Total" },
        { 4, "CNPJ Inválido", "Decremento" },
        { 5, "Aderente", "Total" },
        { 6, "Pré Analisados", "Decremento" },
        { 7, "Não Analisados", "Total" }
    }
)
```

| Coluna | Papel |
|---|---|
| `Ordem` | Chave de roteamento e ordenação do eixo (configurar "Classificar por coluna" de `Etapa` por `Ordem`) |
| `Etapa` | Rótulo do eixo |
| `Tipo` | Define se a barra é sólida (Total) ou flutuante (Decremento) |

**Regra estrutural:** os tipos **alternam** Total → Decremento → Total. A `Cascata Base` depende disso (usa sempre `Ordem + 1`).

### 22.2 `GoLive_Projeto` e `GoLive_Trizy`

| Tabela | Conteúdo | Colunas usadas |
|---|---|---|
| `GoLive_Projeto` | Data de go-live **planejada** por terminal | `Terminal_Trizy`, `Data Go Live` |
| `GoLive_Trizy` | Data de go-live **efetiva** por terminal; não é fonte da Cobertura Real vigente | `Terminal_Trizy`, `Data Go Live` |

Requisitos para o uso de datas de go-live (não se aplicam à Cobertura Real vigente):
1. `Terminal_Trizy` deve ser **idêntico** ao texto de `cst_KPIs[terminal]` (o `TREATAS` não normaliza espaços ou acentos; maiúsculas são indiferentes no DAX).
2. Linhas com `Data Go Live` em branco são ignoradas (terminal ainda não entrou).
3. Se um terminal tiver mais de uma data, **vale a mais antiga** (união dos pares).

> Origem e estrutura completa dessas tabelas ainda não foram documentadas (§33).

---

## 23. Medidas de volume

### 23.1 `Volume Projeto`

```dax {preview="false"}
Volume Projeto =
CALCULATE (
    DISTINCTCOUNTNOBLANK ( cst_KPIs[agendamento_id_BASE] ),
    KEEPFILTERS ( cst_KPIs[STATUS_ESCOPO] <> "Fora do escopo - terminal" )
)
```

- **Conta:** agendamentos dos 6 terminais do projeto (inclui envasado e documento inválido).
- **Por que `<>` terminal:** é o único status que significa "fora do projeto"; todos os demais já passaram pelo `MapaLocal`.
- **`KEEPFILTERS`:** se o visual filtrar `STATUS_ESCOPO`, faz interseção em vez de sobrescrever.
- **Cascata:** barra 1.

### 23.2 `Volume Envasado`

```dax {preview="false"}
Volume Envasado =
CALCULATE (
    DISTINCTCOUNTNOBLANK ( cst_KPIs[agendamento_id_BASE] ),
    KEEPFILTERS ( cst_KPIs[STATUS_ESCOPO] = "Fora do escopo - óleo envasado" )
)
```

- **Conta:** envasado dentro dos terminais do projeto.
- **Cascata:** barra 2 (decremento).

### 23.3 `Volume Apto`

```dax {preview="false"}
Volume Apto =
DISTINCTCOUNTNOBLANK ( cst_KPIs[agendamento_id_APTO] )
```

- **Conta:** terminal do projeto e não envasado.
- **Substituiu** a versão que contava na md com lista de terminais própria, `ALL` e datas reconstruídas.
- **Identidade:** `Volume Apto = Volume Projeto − Volume Envasado`.
- **Cascata:** barra 3. Denominador da % Aderência.

### 23.4 `Volume Aderente`

```dax {preview="false"}
Volume Aderente =
DISTINCTCOUNTNOBLANK ( cst_KPIs[agendamento_id_ADERENTE] )
```

- **Conta:** APTO com documento válido (presente na int).
- **Cascata:** barra 5. Numerador da % Aderência e denominador da % Eficiência.

### 23.5 `Volume CNPJ Invalido`

```dax {preview="false"}
Volume CNPJ Invalido =
[Volume Apto] - [Volume Aderente]
```

- **Equivale a:** status "Fora do escopo - documento".
- **Por que subtração:** garante que a cascata feche por construção, mesmo que surja um novo status entre APTO e ADERENTE.
- **Cascata:** barra 4.

### 23.6 `Volume Eficiente`

```dax {preview="false"}
Volume Eficiente =
DISTINCTCOUNTNOBLANK ( cst_KPIs[agendamento_id_EFICIENTE] )
```

- **Conta:** ADERENTE com `ATD_CONCLUIDO = true` (concluído, em andamento, liberado, bloqueio identificado).
- **Cascata:** barra 6 ("Pré Analisados").

### 23.7 `Volume Nao Analisado`

```dax {preview="false"}
Volume Nao Analisado =
[Volume Aderente] - [Volume Eficiente]
```

- **Cascata:** barra 7.

### 23.8 `Volume Escopo`

```dax {preview="false"}
Volume Escopo =
[Volume Aderente]
```

- **Alias** mantido para compatibilidade, incluindo a Cobertura Prevista.
- Antes filtrava `STATUS_ESCOPO` por texto ("Localizado"/"Sem pedido"); com a M atual dava o mesmo número, mas dependia do texto do status.

---

## 24. Medidas percentuais

### 24.1 `% Aderência`

```dax {preview="false"}
% Aderência =
DIVIDE ( [Volume Aderente], [Volume Apto] )
```

$$\%\text{Aderência} = \frac{\text{Aderente}}{\text{Apto}} = \frac{\text{barra 5}}{\text{barra 3}}$$

**Leitura de negócio:** do volume que deveríamos analisar (projeto, sem envasado), quanto tem condição cadastral (CNPJ válido) de ser analisado. A perda é 100% atribuível a documento inválido.

### 24.2 `% Eficiência`

```dax {preview="false"}
% Eficiência =
DIVIDE ( [Volume Eficiente], [Volume Aderente] )
```

$$\%\text{Eficiência} = \frac{\text{Eficiente}}{\text{Aderente}} = \frac{\text{barra 6}}{\text{barra 5}}$$

**Leitura de negócio:** do volume analisável, quanto o time efetivamente pré-analisou.

### 24.3 Garantias

- Ambas ficam entre 0% e 100% (inclusões garantidas pela M).
- `DIVIDE` devolve BLANK quando o denominador é zero (linha vazia em vez de erro).

---

## 25. Cobertura Prevista e Cobertura Real

### 25.1 Cobertura Prevista: go-live planejado

```dax {preview="false"}
Cobertura Prevista =
VAR Janela =
    GENERATE (
        FILTER (
            ALL ( GoLive_Projeto[Terminal_Trizy], GoLive_Projeto[Data Go Live] ),
            NOT ISBLANK ( GoLive_Projeto[Data Go Live] )
        ),
        FILTER (
            ALL ( cst_KPIs[data_dia] ),
            cst_KPIs[data_dia] >= GoLive_Projeto[Data Go Live]
        )
    )
RETURN
    DIVIDE (
        CALCULATE (
            [Volume Escopo],
            KEEPFILTERS (
                TREATAS (
                    SELECTCOLUMNS ( Janela, "T", GoLive_Projeto[Terminal_Trizy], "D", cst_KPIs[data_dia] ),
                    cst_KPIs[terminal],
                    cst_KPIs[data_dia]
                )
            )
        ),
        [Volume Escopo]
    )
```

### 25.2 Cobertura Real: presença no Controle

**Cobertura Real = agendamentos aderentes distintos com registro no Controle ÷ todos os agendamentos aderentes distintos no mesmo recorte.**

- **Denominador:** `[Volume Aderente]`, incluindo tanto `Localizado na JDE` quanto `Sem pedido em aberto na JDE`. O escopo apto não é o denominador.
- **Numerador (`Volume Cobertura Real`):** IDs aderentes no recorte que também constam em `fAtd_Controle[Agendamento]`. Compare chaves em formato compatível e conte cada agendamento somente uma vez.
- **Registro é suficiente:** não exige pedido, situação preenchida nem conclusão. A ausência de pedido é um resultado a analisar, não uma exclusão da fila. A eficiência continua sujeita às regras de situação do §13.
- **Datas:** período, unidade e seleção de agendamento delimitam os aderentes. A data de criação organiza o recorte, mas não serve como prova de cobertura. A classificação não exige go-live nem compara a data do lançamento no Log com a data de criação.
- **Meta:** 100% significa que todos os aderentes do recorte constam no Controle. Com aderentes e nenhum registro, o resultado esperado é 0%; sem aderentes, não há percentual a calcular.

A expressão abaixo documenta a composição do indicador, sem reproduzir a implementação não conferida do numerador no modelo publicado:

```dax
Cobertura Real =
DIVIDE ( COALESCE ( [Volume Cobertura Real], 0 ), [Volume Aderente] )
```

### 25.3 Reconciliação operacional

| Aderente? | Encontrado no Controle? | Efeito na Cobertura Real |
|---|---|---|
| Sim | Sim | Entra no numerador e no denominador, com ou sem pedido |
| Sim | Não | Entra só no denominador; deve aparecer na lista de faltantes |
| Não | Sim ou não | Não entra em nenhum dos dois |

**Aderentes faltantes = Volume Aderente − Volume Cobertura Real**, no mesmo recorte. Se o visual exibir várias linhas JDE para um agendamento, reconcilie por **ID distinto**, não pelo número de linhas.

### 25.4 Prevista × Real

A Prevista usa o go-live **planejado** por terminal e o dia de criação. A Real usa o **registro no Controle**. São critérios diferentes: datas planejada e efetiva iguais não obrigam as coberturas a coincidir; uma unidade pode ter registros no Controle sem uma data planejada cadastrada.

## 26. Gráfico de cascata

### 26.1 Medida roteadora

```dax {preview="false"}
Cascata =
SWITCH (
    SELECTEDVALUE ( dCascata[Ordem] ),
    1, [Volume Projeto],
    2, [Volume Envasado],
    3, [Volume Apto],
    4, [Volume CNPJ Invalido],
    5, [Volume Aderente],
    6, [Volume Eficiente],
    7, [Volume Nao Analisado]
)
```

### 26.2 Medidas de apresentação (inalteradas)

```dax {preview="false"}
Cascata Total =
IF ( SELECTEDVALUE ( dCascata[Tipo] ) = "Total", [Cascata] )
```

```dax {preview="false"}
Cascata Decremento =
IF ( SELECTEDVALUE ( dCascata[Tipo] ) = "Decremento", [Cascata] )
```

```dax {preview="false"}
Cascata Base =
VAR Ordem = SELECTEDVALUE ( dCascata[Ordem] )
RETURN
    IF (
        SELECTEDVALUE ( dCascata[Tipo] ) = "Decremento",
        CALCULATE ( [Cascata], REMOVEFILTERS ( dCascata ), dCascata[Ordem] = Ordem + 1 )
    )
```

### 26.3 Mecânica visual (barras empilhadas)

```mermaid {preview="true"}
flowchart LR
    subgraph Barra Total
        T1[Cascata Total<br/>barra sólida desde zero]
    end
    subgraph Barra Decremento
        B1[Cascata Base<br/>invisível = total seguinte] --> D1[Cascata Decremento<br/>visível, empilhada em cima]
    end
```

| Série | Cor | Papel |
|---|---|---|
| `Cascata Base` | Transparente | "Levanta" o decremento até a altura do total seguinte |
| `Cascata Decremento` | Laranja | Mostra a perda entre dois totais |
| `Cascata Total` | Azul | Mostra o saldo de cada estágio |

Topo do decremento = Base + Decremento = total seguinte + perda = **total anterior**. Por isso o decremento "flutua" exatamente entre as duas barras azuis.

### 26.4 Fluxo do funil na cascata

```mermaid {preview="true"}
flowchart TD
    A[1. Terminais do Projeto<br/>Volume Projeto] -->|menos| B[2. Óleo Envasado<br/>Volume Envasado]
    B --> C[3. Escopo Apto<br/>Volume Apto]
    C -->|menos| D[4. CNPJ Inválido<br/>Apto - Aderente]
    D --> E[5. Aderente<br/>Volume Aderente]
    E -->|menos| F[6. Pré Analisados<br/>Volume Eficiente]
    F --> G[7. Não Analisados<br/>Aderente - Eficiente]
```

### 26.5 O que mudou em relação à cascata antiga

| Aspecto | Antes | Depois |
|---|---|---|
| Fonte | md (`ALL` + lista de terminais própria) | `cst_KPIs` |
| Filtro de unidade | Ignorado (só alterava datas) | Respeitado |
| Envasado | Escondido em "Não Integrado" após a correção M | Barra própria "Óleo Envasado" |
| "Não Integrado" | Existia (sempre ~0 + envasado) | Removida (todo aderente está na int) |
| "Pendência" | Contava como pré-analisado | Não conta (regra da M) |
| Comparação de IDs | `FORMAT` × `TRIM` (número ↔ texto) | Desnecessária |

---

## 27. Identidades matemáticas e reconciliação

### 27.1 Identidades garantidas por construção

$$\text{Projeto} - \text{Envasado} = \text{Apto}$$
$$\text{Apto} - \text{CNPJ Inválido} = \text{Aderente}$$
$$\text{Aderente} - \text{Pré Analisados} = \text{Não Analisados}$$
$$\%\text{Aderência} = \frac{\text{barra 5}}{\text{barra 3}} \qquad \%\text{Eficiência} = \frac{\text{barra 6}}{\text{barra 5}}$$

A primeira identidade depende da M (APTO = projeto sem envasado); as demais são algébricas (subtrações).

### 27.2 Reconciliação com o dashboard de 25/11/2026 (período 26/10 a 25/11)

| Etapa | Valor exibido | Conferência |
|---|---:|---|
| 1. Terminais do Projeto | 12.111 | – |
| 2. Óleo Envasado | 1.073 | – |
| 3. Escopo Apto | 11.038 | 12.111 − 1.073 = 11.038 ✅ |
| 4. CNPJ Inválido | 7.524 | 11.038 − 3.514 = 7.524 ✅ |
| 5. Aderente | 3.514 | – |
| 6. Pré Analisados | 544 | 3.514 − 2.970 = 544 ✅ |
| 7. Não Analisados | 2.970 | – |
| **% Aderência (card)** | **31,84%** | 3.514 ÷ 11.038 = 31,84% ✅ |
| **% Eficiência (card)** | **15,48%** | 544 ÷ 3.514 = 15,48% ✅ |
| % Eficiência total (tabela) | 15,48% | ✅ |

**Leitura:** a maior perda do funil é **CNPJ inválido (68% do Escopo Apto)**. É o principal alavancador da Aderência e merece investigação de causa (ver §33).

---

## 28. Mapa visual × medida

| Visual | Medidas | Fonte efetiva | Reconcilia? |
|---|---|---|---|
| Card % Cobertura Prevista (63,92%) | `Cobertura Prevista` + tração | cst + GoLive_Projeto | ✅ = total da tabela |
| Card % Cobertura Real | `Cobertura Real` + tração | Aderentes de `cst_KPIs` × IDs de `fAtd_Controle` | Comparar com o total no mesmo recorte (§25) |
| Card % Aderência (31,84%) | `% Aderência` + tração | cst | ✅ = cascata |
| Card % Eficiência (15,48%) | `% Eficiência` + tração | cst | ✅ = cascata e tabela |
| Cascata "Por que não atuamos em 100% do escopo" | `Cascata Total/Decremento/Base` | cst | ✅ |
| Evolução Diária (%) | 4 percentuais por `data_dia` | cst | ✅ (mesmas medidas) |
| Indicadores por Unidade | Coberturas, Aderência, Eficiência por `cst_KPIs[Local]` | cst | ✅ Total 31,84% = card (corrigido em 25/11, ver §28.1) |
| Leitura Executiva – cartões | `Volume Escopo` (3.514), `Volume Eficiente` (544), `Volume Nao Analisado` (2.970) | cst | ✅ = cascata |
| Leitura Executiva – texto e barra | `Leitura 1`, `Leitura Unidades`, barra 15,48% / 84,52% | cst | ✅ (§30B) |
| Tabelas com campos da JDE por agendamento | Campos de `cst`, `int` e `brg_Agend_Pedido` | brg (left join int × fJDE) | Aderentes sem pedido aparecem com JDE em branco (V30) |
| Tração (p.p./sem) nos cards | `Tração Cobertura Prevista/Real`, `Tração Aderência`, `Tração Eficiência` | Série diária de cada medida; go-live para a Prevista e Controle para a Real | Ver §30A |

### 28.1 Caso resolvido: Aderência 100% na tabela por unidade

| Item | Detalhe |
|---|---|
| **Sintoma** | Coluna % Aderência com 100,00% em todas as unidades e no total, enquanto o card mostrava 31,84% com a mesma medida |
| **Causa raiz** | **Filtro no nível do visual** em `cst_KPIs[STATUS_ESCOPO]` (herdado da versão de 18/11), restringindo a tabela aos status aderentes |
| **Mecanismo** | Com o visual limitado aos aderentes, o `Volume Apto` (denominador) ficava igual ao `Volume Aderente`. As demais colunas não mudavam porque Eficiência e Coberturas já trabalham só sobre Aderente |
| **Por que o total também falhava** | O filtro atingia o visual inteiro, não só as linhas. Um problema de contexto de linha teria deixado o total igual ao card |
| **Hipótese descartada** | `Local` vindo de outra tabela – confirmado que vem de `cst_KPIs[Local]` |
| **Correção** | Filtro removido do painel "Filtros neste visual" |
| **Lição** | Nenhum visual do funil deve ter filtro próprio em `STATUS_ESCOPO` ou nas colunas de ID; o recorte de escopo já está nas medidas (regra L21) |

### 28.2 Reconciliação da tabela por unidade (25/11/2026, período 26/10 a 25/11)

> **Histórico de 25/11:** a coluna Real abaixo usava go-live efetivo. Não representa a cobertura por presença no Controle e não deve ser comparada como se fosse a mesma métrica.

| Local | Cobertura Prevista | Cobertura Real histórica (go-live) | % Aderência | % Eficiência |
|---|---:|---:|---:|---:|
| CAMPO GRANDE | – | 37,32% | 32,18% | 7,84% |
| JOACABA | 70,82% | 44,12% | 61,50% | 21,49% |
| PORTO_FRANCO | – | 50,77% | 58,75% | 8,17% |
| RONDO | 100,00% | 71,13% | 25,22% | 13,83% |
| UBER_365 | 100,00% | 100,00% | **8,66%** | 6,02% |
| UBER_AGRO | 100,00% | 100,00% | 31,53% | 21,45% |
| **Total** | **63,92%** | **61,55%** | **31,84%** | **15,48%** |

Totais idênticos aos cards ✅.

**Leituras de negócio (fatos do painel, causas a investigar):**
- **UBER_365** tinha cobertura histórica por go-live de 100%, mas só 8,66% de aderência: quase todo o volume apto da unidade cai em CNPJ inválido. É o principal ponto da pendência A4.
- **RONDO** tem 25,22% de aderência com cobertura prevista de 100%: segundo maior foco de CNPJ inválido.
- **JOACABA** e **PORTO_FRANCO** têm as maiores aderências (61,50% e 58,75%), o que sugere que o problema de documento não é uniforme entre unidades e pode estar ligado ao extrato ou ao cadastro de cada terminal.
- **UBER_365** e **CAMPO GRANDE** têm as menores eficiências (6,02% e 7,84%) entre as unidades em go-live real.

---

## 29. Comportamento por contexto de filtro

| Contexto | Volumes e % | Coberturas | Cascata |
|---|---|---|---|
| Sem filtro | Total da janela | Total ponderado pelo volume | Total |
| Slicer Unidade | Só a unidade | Prevista: pares da unidade ∩ go-live planejado. Real: presença no Controle entre aderentes da unidade | **Agora respeita** |
| Slicer Data_Criação | Só o período | Prevista: pares ∩ período. Real: período recorta os aderentes por criação, não os registros do Log por data | Respeita |
| Linha por `Local` (tabela) | Por unidade | Por unidade | – |
| Eixo `data_dia` (gráfico) | Por dia | Prevista: degrau no go-live planejado. Real: parcela dos aderentes criados no dia que constam no Controle | – |
| Slicer Faixa_Dias_Atuação / Frete | Respeita se a coluna filtrar a cst | Idem | Idem |
| Dia corrente | Eficiência subestimada (não atendido ainda) | – | Pré Analisados baixo |

---

## 30. Histórico da reforma DAX (antes × depois)

| Medida | Antes | Depois | Motivo |
|---|---|---|---|
| `Volume Apto` | Contava na md com `ALL`, lista de terminais própria, datas reconstruídas da cst; incluía envasado | `DISTINCTCOUNTNOBLANK(cst[agendamento_id_APTO])` | Envasado no denominador; contexto diferente do numerador |
| `Volume Escopo` | `STATUS_ESCOPO IN {Localizado, Sem pedido}` | Alias de `[Volume Aderente]` | Mesmo número, sem dependência de texto |
| `Cascata` | Base própria na md, IDs convertidos, regra de concluído própria com "Pendência", ignorava unidade | `SWITCH` sobre medidas de volume | Bater com cards, respeitar filtros |
| `dCascata` | Escopo Previsto → CNPJ Inválido → Escopo Válido → Não Integrado → Integrado → Pré Analisados → Não Analisados | Terminais do Projeto → Óleo Envasado → Escopo Apto → CNPJ Inválido → Aderente → Pré Analisados → Não Analisados | Envasado explícito; "Não Integrado" sempre zero |
| Novas | – | `Volume Projeto`, `Volume Envasado`, `Volume CNPJ Invalido`, `Volume Nao Analisado` | Etapas da cascata como medidas reutilizáveis |
| Inalteradas | `% Aderência`, `% Eficiência`, `Volume Aderente`, `Volume Eficiente`, Coberturas, `Cascata Total/Decremento/Base`, `data_dia` | – | – |

---

## 30A. Medidas de tração

### 30A.1 Conceito

A tração é a **inclinação de uma regressão linear ponderada** do indicador diário contra o tempo, convertida para semana:

$$\beta = \frac{\sum w_i (x_i-\bar{x}_w)(y_i-\bar{y}_w)}{\sum w_i (x_i-\bar{x}_w)^2} \qquad \text{Tração} = 7\beta$$

| Símbolo | Significado |
|---|---|
| $x_i$ | Dias desde o primeiro dia do filtro |
| $y_i$ | Indicador do dia (fração) |
| $w_i$ | Volume do denominador do dia (peso) |
| $\bar{y}_w$ | Média ponderada = **valor do card** no período |

**Unidade:** o resultado sai em fração por semana (0,1404) e o card formata como p.p. (14,04). Em texto, multiplicar por 100.

### 30A.2 Regras de negócio (decididas em 25/11)

| Regra | Decisão | Implementação |
|---|---|---|
| Dia com volume e sem atuação | **Conta como 0%** | `COALESCE(numerador, 0)` |
| Dia sem volume no denominador | Sai da série | `FILTER([@Den] > 0)` |
| Dia corrente (incompleto) | **Mantido** – está incompleto no numerador e no denominador | `DataFim = MAX(data_dia)` |
| Peso dos dias | **Proporcional ao volume do denominador** nas 4 medidas | Regressão ponderada |
| Janela | Do primeiro ao último dia do filtro (acompanha o slicer) | `MIN`/`MAX(data_dia)` |
| Mínimo de pontos | 7 dias com volume | `N >= 7`, senão BLANK |

**Por que ponderar:** a média ponderada da série é igual ao valor do card, e dias de pouco volume (fins de semana, dia corrente) não pesam como dias cheios.

### 30A.3 Pares numerador/denominador

| Medida | Y diário | Peso $w$ |
|---|---|---|
| `Tração Eficiência` | `Volume Eficiente ÷ Volume Aderente` | `Volume Aderente` |
| `Tração Aderência` | `Volume Aderente ÷ Volume Apto` | `Volume Apto` |
| `Tração Cobertura Prevista` | `Cobertura Prevista` | `Volume Escopo` |
| `Tração Cobertura Real` | `Cobertura Real` pela Controle | `Volume Aderente` (`Volume Escopo` é alias) |

### 30A.4 Código

**Eficiência** (Aderência é idêntica trocando `Volume Eficiente` → `Volume Aderente` e `Volume Aderente` → `Volume Apto`):

```dax {preview="false"}
Tração Eficiência =
VAR DataFim    = MAX ( cst_KPIs[data_dia] )
VAR DataInicio = MIN ( cst_KPIs[data_dia] )
VAR Serie =
    FILTER (
        ADDCOLUMNS (
            CALENDAR ( DataInicio, DataFim ),
            "@X", DATEDIFF ( DataInicio, [Date], DAY ),
            "@Num",
                VAR d = [Date]
                RETURN CALCULATE ( COALESCE ( [Volume Eficiente], 0 ),
                                   REMOVEFILTERS ( cst_KPIs[data_dia] ), cst_KPIs[data_dia] = d ),
            "@Den",
                VAR d = [Date]
                RETURN CALCULATE ( [Volume Aderente],
                                   REMOVEFILTERS ( cst_KPIs[data_dia] ), cst_KPIs[data_dia] = d )
        ),
        [@Den] > 0
    )
VAR N      = COUNTROWS ( Serie )
VAR SomaW  = SUMX ( Serie, [@Den] )
VAR MediaX = DIVIDE ( SUMX ( Serie, [@Den] * [@X] ), SomaW )
VAR MediaY = DIVIDE ( SUMX ( Serie, [@Num] ), SomaW )
VAR Numerador =
    SUMX ( Serie, [@Den] * ( [@X] - MediaX ) * ( DIVIDE ( [@Num], [@Den] ) - MediaY ) )
VAR Denominador =
    SUMX ( Serie, [@Den] * POWER ( [@X] - MediaX, 2 ) )
RETURN
    IF ( NOT ISBLANK ( DataFim ) && N >= 7, DIVIDE ( Numerador, Denominador ) * 7 )
```

**Cobertura Prevista** (Real é idêntica trocando `[Cobertura Prevista]` por `[Cobertura Real]`):

```dax {preview="false"}
Tração Cobertura Prevista =
VAR DataFim    = MAX ( cst_KPIs[data_dia] )
VAR DataInicio = MIN ( cst_KPIs[data_dia] )
VAR Serie =
    FILTER (
        ADDCOLUMNS (
            CALENDAR ( DataInicio, DataFim ),
            "@X", DATEDIFF ( DataInicio, [Date], DAY ),
            "@Den",
                VAR d = [Date]
                RETURN CALCULATE ( [Volume Escopo],
                                   REMOVEFILTERS ( cst_KPIs[data_dia] ), cst_KPIs[data_dia] = d ),
            "@Y",
                VAR d = [Date]
                RETURN CALCULATE ( COALESCE ( [Cobertura Prevista], 0 ),
                                   REMOVEFILTERS ( cst_KPIs[data_dia] ), cst_KPIs[data_dia] = d )
        ),
        [@Den] > 0
    )
VAR N      = COUNTROWS ( Serie )
VAR SomaW  = SUMX ( Serie, [@Den] )
VAR MediaX = DIVIDE ( SUMX ( Serie, [@Den] * [@X] ), SomaW )
VAR MediaY = DIVIDE ( SUMX ( Serie, [@Den] * [@Y] ), SomaW )
VAR Numerador =
    SUMX ( Serie, [@Den] * ( [@X] - MediaX ) * ( [@Y] - MediaY ) )
VAR Denominador =
    SUMX ( Serie, [@Den] * POWER ( [@X] - MediaX, 2 ) )
RETURN
    IF ( NOT ISBLANK ( DataFim ) && N >= 7, DIVIDE ( Numerador, Denominador ) * 7 )
```

### 30A.5 Fluxo de cálculo

```mermaid {preview="true"}
flowchart TD
    A[MIN e MAX data_dia<br/>no filtro] --> B[CALENDAR: um dia por linha]
    B --> C[Para cada dia: X, numerador com 0 e peso]
    C --> D{Peso > 0?}
    D -- não --> E[Dia descartado]
    D -- sim --> F[Série]
    F --> G[Médias ponderadas de X e Y]
    G --> H[Inclinação ponderada]
    H --> I{N >= 7?}
    I -- não --> J[BLANK]
    I -- sim --> K[Inclinação × 7 = p.p./semana]
```

### 30A.6 Resultado em 25/11/2026

| Card | Versão anterior | Versão atual |
|---|---:|---:|
| Cobertura Prevista | 12,96 | **10,84** |
| Cobertura Real histórica (go-live) | 20,99 | **24,70** |
| Aderência | 3,82 | **6,05** |
| Eficiência | 11,11 | **14,04** |

A versão anterior descartava dias com 0%, dava o mesmo peso a todos os dias e começava a janela em `MAX − 29` (perdia 26/10).

### 30A.7 Como ler

- **Eficiência e Aderência:** ritmo de evolução do time e do cadastro. Na Eficiência, os dias de outubro e início de novembro sem atuação entram como 0%, então o número representa a **rampa de entrada da atuação**.
- **Tração da Prevista:** acompanha o calendário planejado de implantação.
- **Tração da Real:** acompanha a evolução da proporção diária de aderentes registrados no Controle. Não mede implantação nem conclusão. Os valores históricos por go-live do §30A.6 não se aplicam à regra vigente.
- **Cuidado:** os 0% iniciais só são reais se não houve atuação. Se houver log de outubro fora de "Controle Pre Analise", a tração da Eficiência fica inflada (L22).

### 30A.8 Tração × gráfico Evolução Diária

O gráfico usa `% Eficiência` (BLANK em dia sem atuação) e **mostra lacunas nesses dias – comportamento intencional**, decidido pelo negócio para deixar explícitos os dias sem atuação. A tração trata os mesmos dias como 0%. As duas leituras são consistentes: a lacuna no gráfico é o 0% da regressão.

> Atenção: a lacuna também aparece em dia **sem volume aderente** (denominador zero). Nesse caso não é "não atuou", é "não havia o que atuar". Na janela atual, todos os dias têm volume aderente, então as lacunas significam ausência de atuação.

---

## 30B. Leitura Executiva

### 30B.1 Texto principal

```dax {preview="false"}
Leitura 1 =
VAR _ini    = MIN ( cst_KPIs[data_dia] )
VAR _fim    = MAX ( cst_KPIs[data_dia] )
VAR _tracao = [Tração Eficiência]

VAR _txtPeriodo =
    IF (
        ISBLANK ( _ini ),
        "não identificado",
        FORMAT ( _ini, "dd/mm/yyyy" ) & " a " & FORMAT ( _fim, "dd/mm/yyyy" )
    )

VAR _txtTracao =
    IF (
        ISBLANK ( _tracao ),
        "",
        ", com tração de " &
        IF ( _tracao >= 0, "+", "" ) &
        FORMAT ( _tracao * 100, "0.00" ) &
        " p.p. por semana"
    )

RETURN
    "No período " & _txtPeriodo &
    ", a Pré-Análise atuou em " &
    FORMAT ( [Volume Eficiente], "#,0" ) &
    " dos " &
    FORMAT ( [Volume Escopo], "#,0" ) &
    " agendamentos do escopo, alcançando " &
    FORMAT ( [% Eficiência], "0.00%" ) &
    " de eficiência" &
    _txtTracao & "." & UNICHAR ( 10 ) &
    "Com isso, o escopo fica assim:"
```

| Trecho | Medida | Valor em 25/11 | Bate com |
|---|---|---:|---|
| Período | `MIN`/`MAX(data_dia)` | 26/10 a 25/11 | Cabeçalho |
| "atuou em" | `Volume Eficiente` | 544 | Barra 6 e cartão |
| "dos" | `Volume Escopo` | 3.514 | Barra 5 e cartão |
| "de eficiência" | `% Eficiência` | 15,48% | Card |
| "tração de" | `Tração Eficiência × 100` | +14,04 | Card |

### 30B.2 Frase das unidades

O trecho a seguir é o **código documentado em 25/11**, não uma confirmação do texto exibido hoje no BI.

```dax {preview="false"}
Leitura Unidades =
VAR _unidades =
    FILTER (
        ADDCOLUMNS (
            VALUES ( cst_KPIs[Local] ),
            "@Ef", [% Eficiência],
            "@CR", [Cobertura Real]
        ),
        [@CR] > 0 && NOT ISBLANK ( [@Ef] )
    )
VAR _piores = TOPN ( 2, _unidades, [@Ef], ASC )
VAR _nomes  = CONCATENATEX ( _piores, cst_KPIs[Local], " e ", [@Ef], ASC )
RETURN
    IF (
        COUNTROWS ( _unidades ) > 1,
        _nomes & " têm os menores resultados de atuação entre as unidades em Go Live."
    )
```

- **Na regra vigente**, `Cobertura Real > 0` identifica unidades com pelo menos um agendamento aderente registrado no Controle. Não comprova go-live. Se o texto publicado ainda disser “em Go Live”, há uma divergência de interpretação: o rótulo coerente seria “entre as unidades com registros na Controle”, ou o go-live deveria ser apurado separadamente.
- **"Resultado":** `% Eficiência`.
- Em 25/11: **UBER_365 (6,02%)** e **CAMPO GRANDE (7,84%)**.
- Unidade sem nenhuma atuação (eficiência BLANK) fica fora da comparação.

### 30B.3 Cartões e barra

| Elemento | Medida | Valor em 25/11 |
|---|---|---:|
| Volume Escopo | `Volume Escopo` | 3.514 |
| Volume Eficiente | `Volume Eficiente` | 544 |
| Volume Não Analisado | `Volume Nao Analisado` | 2.970 |
| Barra – atuado | `% Eficiência` | 15,48% |
| Barra – não atuado | `1 − % Eficiência` | 84,52% |

### 30B.4 Medidas descontinuadas

`Atuados`, `Escopo Válido` (3.784), `% Cobertura Atuação` (14,38%), `Variação Cobertura p.p.` ("+0,0 p.p. no mês") e `Período Analisado` deixaram de ser usadas pela Leitura Executiva. Remover se nenhum outro visual depender delas.


---

# PARTE III – GOVERNANÇA

## 31. Limitações conhecidas e riscos aceitos

| # | Item | Impacto | Status |
|---|---|---|---|
| L1 | "Localizado" compara destino (Trizy) × cliente (JDE), sem pedido e planta | Só leitura de "Localizado" | Aceito |
| L2 | `CPF_CNPJ_SHIPTO` não usado | Nenhum | Oportunidade |
| L3 | `ATD_CONCLUIDO` por `Text.Contains` em todas as situações | Pode incluir "Não liberado" | Aceito |
| L4 | Pasta mãe lê qualquer `.xlsx` com aba "Log" | Atuações fictícias | Governança da pasta |
| L5 | Aba/cabeçalho do Log renomeado ⇒ arquivo vazio sem erro | Eficiência subestimada | Monitorar `PASTA_ORIGEM` |
| L6 | Arquivo Trizy sem coluna de destino entra pela 1ª aba | CNPJ "Inválido" em massa | Monitorar `CPF_CNPJ_ORIGEM` |
| L7 | Duas colunas "3039" no mesmo arquivo | Refresh quebra | Erro explícito |
| L8 | Saldo JDE não conversível ⇒ 0 | Pedido descartado | Baixo |
| L9 | `FAT DATE` com valor de preenchimento | Pedido tratado como faturado | Validar amostra |
| L10 | Lista de envasados fixa | SKU novo não excluído | Manutenção |
| L11 | Terminal com grafia diferente | Fora do escopo indevido | Manutenção do `MapaLocal` |
| L12 | Colunas de evento Int64 | Erros de célula | Ignorado |
| L13 | Dataflow JDE desatualizado | Carteira velha | Monitorar dataflow |
| L14 | md ainda carregando sem uso | Refresh mais lento | Desativar se nenhum visual usar |
| L16 | `fJDE_Pedidos` com CFOP arbitrário | Leitura de CFOP | Aceito |
| L17 | Objetos que usavam colunas/status extintos | Quebra | `fJDE_Pedidos` corrigida |
| L18 | `Volume Projeto` e `Volume Envasado` dependem do texto do status | Zeram se o nome mudar na M | Manter nomes; checklist V16 |
| L19 | `TREATAS` da Cobertura Prevista compara terminal pelo texto bruto | A Prevista pode subestimar a cobertura planejada | Padronizar tabelas de go-live |
| L20 | `Cascata Base` exige alternância Total/Decremento | Barra desalinhada se a `dCascata` mudar | Manter estrutura |
| L21 | Filtros no nível do visual sobre `STATUS_ESCOPO` ou colunas de ID | Percentuais distorcidos sem erro (caso A1) | Proibido nos visuais do funil |
| L22 | Tração da Eficiência conta como 0% dias sem log | Inflada se houver atuação não registrada no Controle | Confirmar existência de log de outubro |
| L23 | Tração devolvida em fração | Texto mostra 0,14 em vez de 14,04 se faltar `* 100` | Padrão documentado em §30A.1 |
| L24 | Tração da Prevista reflete o calendário planejado; tração da Real reflete presença no Controle | Confusão entre implantação, registro e conclusão | Comunicar as três leituras separadamente |
| L25 | `brg_Agend_Pedido` repete cada linha de pedido para todos os aderentes do cliente | `VALOR PEDIDO`/`SALDO_ABERTO` inflados se somados | Não resumir na brg; totais pela `fJDE_Pedidos` |
| L26 | Vínculo da brg por cliente, sem planta nem data | Pedido de outra fábrica ou embarque distante aparece ligado ao agendamento | Aceito (mesma regra do status); ver A8 |
| L27 | Detecção automática de relacionamentos cria relações por `agendamento_id` (ex.: brg × md) | Caminhos ambíguos; erro ao criar relação | Desativar a detecção automática no arquivo; conferir relações após nova tabela |
| L28 | `brg_Agend_Pedido` reavalia a cadeia Trizy no refresh | Refresh mais longo | Desativar carga da `md` (L14) compensa |

---

## 32. Histórico de alterações

### 25/11/2026 – M

| Consulta | Alteração |
|---|---|
| `stg_JDE_Carteira` | Lista só de envasados; linhas removidas; `PRODUTO_EXCLUIDO` extinta |
| `stg_Agendamentos` | `ENVASADO_FLAG`; status "Fora do escopo - óleo envasado"; "Removido por produto" extinto |
| `int_JDE_Trizy_ADMBR` | Remove `ENVASADO_FLAG` |
| `cst_KPIs` | Envasado vindo da stg; sem dependência da md |
| `fAtd_Controle` | Pasta mãe + `PASTA_ORIGEM` |
| `fJDE_Pedidos` | Removido filtro de `PRODUTO_EXCLUIDO` |

### 25/11/2026 – DAX

| Objeto | Alteração |
|---|---|
| `Volume Apto` | Reescrita sobre a cst |
| `Volume Escopo` | Alias de Aderente |
| `Cascata`, `dCascata` | Reescritas; nova etapa "Óleo Envasado" |
| Novas medidas | Projeto, Envasado, CNPJ Inválido, Não Analisado |
| Visual Indicadores por Unidade | Removido filtro de visual em `STATUS_ESCOPO` (A1) |
| Leitura Executiva | Cartões, texto (`Leitura 1`), barra e frase das unidades (`Leitura Unidades`) alinhados à cst |
| Trações (4) | Regressão ponderada pelo volume; dia sem atuação = 0%; janela = filtro |
| Gráfico Evolução Diária | Mantidas as lacunas nos dias sem eficiência (decisão de negócio) |

---

### 27/11/2026 – Revisão documental v4

- Alinhada à regra ativa informada para Cobertura Real: aderentes com ID no Controle ÷ aderentes, sem critério de go-live, pedido ou situação.
- Preservadas a Cobertura Prevista e as reconciliações históricas, sem alteração no Power BI.

### 27/11/2026 – v4.1 (modelo)

| Objeto | Alteração |
|---|---|
| `brg_Agend_Pedido` | Nova consulta M: aderentes da `int` × linhas da `fJDE_Pedidos` por CNPJ, left join, coluna `VINCULO_JDE`, checagem de nomes de colunas |
| Relação `int → brg` | Criada (1:*, direção única) |
| Relação `fJDE_Pedidos → int` | Removida (sumiço de agendamentos sem pedido; ambiguidade com a `cst`) |
| Relação `brg ↔ md` | Criada pela detecção automática e removida (caminho ambíguo) |
| Visuais com campos JDE | Passam a usar a `brg`; validado |

## 33. Pendências abertas

Observadas no dashboard de 25/11/2026 após a reforma:

| # | Pendência | Evidência | Hipótese | Próximo passo |
|---|---|---|---|---|
| ~~A1~~ | ~~Tabela por unidade com % Aderência = 100%~~ | – | **Resolvida:** filtro de visual em `STATUS_ESCOPO` (§28.1) | Fechada |
| ~~A2~~ | ~~Leitura Executiva divergente (3.784 / 14,38%)~~ | – | **Resolvida** (§30B) | Fechada |
| ~~A3~~ | ~~"+0,0 p.p. no mês"~~ | – | **Resolvida:** substituída pela tração semanal da Eficiência | Fechada |
| A4 | CNPJ inválido = 68% do Escopo Apto (7.524 de 11.038), concentrado em **UBER_365 (8,66% de aderência)** e **RONDO (25,22%)** | Cascata e tabela por unidade | Cadastro ou falha de leitura (L6). A diferença entre unidades reforça a hipótese de extrato/terminal | Contar `CPF_CNPJ_ORIGEM` e `Arquivo_Origem` entre os inválidos, por `Local`, começando por UBER_365 |
| ~~A5~~ | ~~Medidas de tração~~ | – | **Resolvida:** revisadas e documentadas (§30A) | Fechada |
| A6 | Estrutura de `GoLive_Projeto` / `GoLive_Trizy` | – | Origem, duplicidade de terminal, relacionamentos | Enviar M ou origem |
| A7 | CAMPO GRANDE e PORTO_FRANCO sem Cobertura Prevista, com Real | Tabela por unidade | Terminais ausentes ou com data vazia em `GoLive_Projeto` | Confirmar se é intencional |
| A8 | Pedido exibido na brg é "do cliente", não "do agendamento" | Vínculo por CNPJ (L26) | Para analisados, o `Pedido` do Log identifica o pedido real | Decidir se a brg deve priorizar o pedido do Log quando existir |

---

## 34. Checklist de validação pós-refresh

| # | Teste | Esperado |
|---|---|---|
| V1 | Soma por `STATUS_ESCOPO` | = linhas da stg = linhas da cst |
| V2 | `COUNTROWS(int)` | = Localizado + Sem pedido |
| V3 | IDs distintos na cst | = linhas da cst |
| V4 | EFICIENTE ≤ ADERENTE ≤ APTO ≤ PROJETO | Sempre |
| V5 | Envasado com APTO preenchido | 0 |
| V6 | Envasado na int | 0 |
| V8 | Status "Removido por produto" | Não existe |
| V9 | `PASTA_ORIGEM` distintos | Meses esperados, sem backups |
| V11 | `CPF_CNPJ_ORIGEM = "Nenhum campo válido"` | Baixo e estável |
| V13 | `COUNTROWS(fJDE_Pedidos)` | = `COUNTROWS(stg_JDE_Carteira)` |
| V15 | Refresh completo | Nenhuma consulta bloqueada |
| **V16** | Cascata: barra 1 − barra 2 = barra 3 | Sempre |
| **V17** | Cascata: barra 3 − barra 4 = barra 5; barra 5 − barra 6 = barra 7 | Sempre |
| **V18** | Card % Aderência = barra 5 ÷ barra 3 | Sempre |
| **V19** | Card % Eficiência = barra 6 ÷ barra 5 = total da tabela | Sempre |
| **V20** | V16–V19 com **uma unidade** selecionada | Sempre |
| **V21** | Tabela por unidade: % Aderência total = card | ✅ Passa (31,84%) |
| **V22** | Leitura Executiva: cartões = barras 5, 6 e 7; texto e barra = card Eficiência | ✅ Passa |
| **V24** | Painel "Filtros neste visual" dos visuais do funil | Sem filtros em `STATUS_ESCOPO` ou colunas de ID (L21) |
| **V25** | Tração no texto da Leitura = card de Eficiência | Sempre |
| **V26** | Slicer com 7 dias | Trações preenchidas; com 6 dias, BLANK |
| **V27** | Frase das unidades | Se usar `Cobertura Real > 0`, a população é de unidades com aderentes no Controle, não de unidades em go-live |
| **V28** | Reconciliação da Cobertura Real | IDs distintos de aderentes com registro + IDs distintos de aderentes faltantes = Volume Aderente, no mesmo recorte |
| **V29** | Agendamento sem pedido ou situação | Se aderente e com ID no Controle, conta uma vez; sem ID no Controle, fica entre os faltantes |
| **V23** | `Volume Envasado` > 0 | Se 0, verificar texto do status na M (L18) |
| **V30** | `DISTINCTCOUNT(brg[agendamento_id])` | = `COUNTROWS(int_JDE_Trizy_ADMBR)` (nenhum aderente sumiu) |
| **V31** | `VINCULO_JDE` × `STATUS_MERGE_JDE` | "Pedido em aberto do cliente" ⇔ "Localizado na JDE"; "Sem pedido em aberto" ⇔ "Sem pedido em aberto na JDE" |
| **V32** | `brg[DES PRODUTO]` distintos | Nenhum envasado (PET, ENVAS, TP 1); se aparecer, incluir em `ProdutosEnvasados` (L10) |
| **V33** | Gerenciar relações | `fJDE_Pedidos` sem relações; `brg` só com `int`; nenhuma relação criada automaticamente (L27) |

---

## 35. Guia de manutenção

| Necessidade | Onde | Como |
|---|---|---|
| Incluir/retirar terminal | `stg_Agendamentos` → `MapaLocal` | **Único lugar.** Nome exato em maiúsculas. Atualizar também as tabelas de go-live |
| Novo SKU envasado | `stg_JDE_Carteira` → `ProdutosEnvasados` | Nome exato |
| Nova grafia de envasado no Trizy | `stg_Agendamentos` → `T5` | `or Text.Contains(...)` |
| Nova situação considerada atuação | `cst_KPIs` → `ATD_CONCLUIDO` | **Único lugar** (não criar regra em DAX) |
| Renomear um status | M **e** `Volume Projeto` / `Volume Envasado` | Manter sincronizado |
| Nova etapa na cascata | `dCascata` + `Cascata` | Manter alternância Total/Decremento e criar a medida de volume correspondente |
| Novo go-live | `GoLive_Projeto` / `GoLive_Trizy` | `Terminal_Trizy` idêntico ao Trizy |
| Alterar janela | `p_DataLimite` | Mudar `-30` |
| Novo mês de log | Nenhuma | Criar subpasta |
| Reduzir refresh | `md_Trizy_Jlh_a_Set` | Desativar carregamento se nenhum visual usar |
| Novo campo da JDE em visual de agendamento | `brg_Agend_Pedido` → `ColunasJDE` | Nome exato do cabeçalho da `fJDE_Pedidos`; a `Checagem` acusa grafia errada |
| Nova tabela no modelo | Gerenciar relações | Conferir e remover relações criadas automaticamente (L27) |

**Regras de ouro:**
1. **Regra de negócio só na M; DAX só conta.** Nunca recriar filtros de terminal, envasado ou concluído em medida.
2. Toda nova medida do funil deve ser `DISTINCTCOUNTNOBLANK` sobre coluna da `cst_KPIs` ou combinação de medidas existentes.
3. Todo visual novo deve usar as medidas da §23–§26, não variações locais.
4. Antes de remover/renomear coluna de uma `stg_*`, verificar Dependências da Consulta.
5. Não renomear aba "Log" nem cabeçalhos; não re-salvar extratos Trizy antigos; não guardar modelos com aba "Log" na pasta do Controle.
6. **Não aplicar filtros de visual em `STATUS_ESCOPO` ou nas colunas de ID.** O escopo já está nas medidas.
7. **Tração:** multiplicar por 100 ao exibir em texto; não trocar o peso nem tratar dia sem atuação como BLANK.
8. **JDE nos visuais de agendamento só pela `brg_Agend_Pedido`.** Não relacionar a `fJDE_Pedidos` a `cst` ou `int`, e não somar valores da JDE na `brg`.

---

## 36. Glossário

| Termo | Definição |
|---|---|
| **BASE** | Todos os agendamentos da janela, exceto descargas |
| **Terminais do Projeto** | BASE nos 6 terminais do `MapaLocal` |
| **Óleo Envasado** | Agendamento com `contrato_operacao` envasado; fora do escopo |
| **APTO / Escopo Apto** | Terminal do projeto e não envasado |
| **CNPJ Inválido** | APTO sem documento válido do destinatário |
| **ADERENTE** | APTO com documento válido (na int) |
| **EFICIENTE / Pré Analisados** | ADERENTE com atuação registrada no Log |
| **Não Analisados** | ADERENTE sem atuação |
| **% Aderência** | Aderente ÷ Apto |
| **% Eficiência** | Eficiente ÷ Aderente |
| **Cobertura Prevista** | Parcela dos aderentes em dias a partir do go-live planejado do terminal |
| **Cobertura Real** | Parcela dos aderentes com ID registrado no Controle, com ou sem pedido e independentemente da situação |
| **Volume Cobertura Real** | Quantidade distinta de agendamentos aderentes com ID registrado no Controle |
| **Localizado na JDE** | Destinatário com linha aberta não envasada na carteira |
| **Eliminação bilateral** | Exclusão do envasado no Trizy e na JDE |
| **Janela** | Hoje−30 dias (BRT) até o refresh |
| **dCascata** | Tabela de etapas que roteia a medida `Cascata` |
| **brg_Agend_Pedido** | Ponte agendamento aderente × linhas de pedido em aberto do mesmo cliente, para exibir campos da JDE |
| **VINCULO_JDE** | "Pedido em aberto do cliente" ou "Sem pedido em aberto", conforme o join da brg |
