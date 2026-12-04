# Tester, modo VALIDAR: entregas 51 (ADR-105, ADR-106, T50-1, T50-2, F02) e 52 (ADR-107)

**Data:** 04/12/2026, das 13:20 às 14:20. O Tester não escreveu nenhuma das correções e não alterou `src/` nem os
instaladores. Código no commit `920a8b8` (entrega 51 = `618651b`, entrega 52 = `70f698b`).

**Arquivos:** produção atual, só copiada (`shutil.copy2`/`cp -p`) e nunca aberta. Bioquímica `b8f4d60a83db490d`,
Hematologia `dbba008d0ab3977f`. No fim os dois sha estavam iguais. Para comparar com a 51 usei os backups da troca da 52:
Bio `_backup_pre_integracao_2026-12-04_0853` (`74952adfca14edb3`) e Hema `_backup_pre_integracao_2026-12-04_1318`
(`b5f1ca69a5144d3c`). Todo o trabalho ficou em `%TEMP%\qcw\tester52\`. Rodei um Excel por vez, e cada script fechou o seu
PID. O Excel da tarefa agendada do DB_SEAC não foi tocado.

**Scripts:** a regressão roda pelo `rodar_suites.py` (driver `%TEMP%\qcw\tester52\preparar_e_rodar.py`). A verificação
própria da 52 é `_arquitetura/agentes/ferramentas/repro_e52_adr107.py`. Ele não usa o `qa_adr107` nem o
`qa_rodadas_cv.Oraculo`: o oráculo é calculado a partir das abas de digitação. Os logs e o JSON ficaram em
`%TEMP%\qcw\tester52\repro\{Bio,Hema}\` e não foram versionados, porque têm valores de CEQ do laboratório. Os dados de
teste são as rodadas `TQA52 R1`, `TQA52 C1` e `TQA52 C2`, as amostras `TQA52-01` a `TQA52-04`, resultados de 104, 97, 92
e 99 sobre um alvo de 100, e o Arquivo Fonte `TESTE-AUDITORIA tester52`. Tudo ficou só nas cópias, que foram descartadas.

## Veredito

| Entrega | Bioquímica | Hematologia |
|---|---|---|
| 51: ADR-105 (filtro único), ADR-106 (De/Até obrigatórios), T50-1, T50-2, data das linhas novas | **VALIDADA** | **VALIDADA** |
| 52: ADR-107 | **VALIDADA COM RESSALVAS** (T52-1, T52-2) | **VALIDADA COM RESSALVAS** (T52-1, T52-2) |

Não achei nenhum P0 nem P1. Os cálculos de viés, ET e Sigma estão certos nos dois provedores, nos dois produtos. As
ressalvas da 52 são do relatório derivado do CEQ (T52-1, P2) e da configuração do mapa Controllab (T52-2, P2). Nenhuma
delas justifica desfazer a troca.

## Regressão (suítes existentes, cópia da produção 52, `--original` = cópia da produção)

| Suíte | Bio | Hema |
|---|---|---|
| qa_adr107 | 8/0 | 9/0 |
| qa_adr105 | 14/0 (T07, T11, T14 PASS; mediana 0,76 s) | 14/0 (mediana 0,55 s) |
| qa_alvos_manual (ADR-106: A03) | 35/0 | 35/0 |
| qa_adr104 (T50-2: E06; T50-1: I02) | 13/0 | 13/0 |
| qa_adr094 (F02, data da linha nova) | 7/0 | 7/0 |
| qa_adr087 (R02, data do registro novo) | 13/1: **V02 = BK-38**, conhecido | 14/0 |
| qa_fluxo_ceq | 13/0, 1 ALERTA (F12, OC-0069, conhecido) | 13/0, 1 ALERTA (idem) |
| qa_rodadas_cv | 12/0 | 12/0 |
| qa_seguranca | 20/0 (TRAVADO) | 20/0 (TRAVADO) |
| qa_rodadas_cv com `--original` = produção **51** | 12/0, R00: 0 diferença em 2.100 células | 12/0, R00: 0 diferença em 2.784 células |

Total, sem contar a linha contra a 51: Bio 135 PASS / 1 FAIL (o conhecido), Hema 137 PASS / 0 FAIL. Não houve suíte instável. O qa_graficos não entrou
na lista desta validação.

A Hema D07 (sem eqProvedor no viés por analito; AR preenchida) e a D06 (6.000 linhas, todas consolidadas) passaram nos
dois produtos.

**Comparação própria 51 × 52** (valores gravados, openpyxl): Estatística G, H, L, T, AC, AD, AJ e AR, linha a linha.
Bio: 0 diferença em 1.040 células. Hema: 0 diferença em 920 células. A migração do provedor por analito não mudou nenhum
valor.

## Verificação própria da 52 (`repro_e52_adr107.py`)

Bio: 15 PASS / 5 FAIL. Hema: 16 PASS / 5 FAIL. **Os 10 FAIL são o mesmo defeito, o T52-1.**

O oráculo, para Ano EP explícito (2025) e Rodada TODAS, como na produção:

- canônico pelo mapa W:Y;
- só o ano do Ano EP;
- sem "SIMULA" no Arquivo Fonte;
- sem NAO AVALIADO;
- resultado e alvo numéricos e diferentes de zero;
- cada chave uma vez;
- bias = (x − alvo)/alvo·100;
- média de |bias| por rodada e depois a média das rodadas (com sinal, idem); N = amostras; NRODADAS = rodadas.

Conferi ET = 1,65·CV + |viés| e Sigma = max(0, (ETp − |viés|)/CVp), com o CVp deduzido do estado anterior. A tolerância
é de 1e-9 relativo, e de 1e-7 no Sigma, porque o CVp é deduzido.

| ID | O que confere | Bio | Hema |
|---|---|---|---|
| D1 (×3) | TÉCNICO digita célula a célula com os eventos ligados: o Provedor vem sozinho, a tabela cresce 1, a nova última linha fica vazia, o Bias% fica na linha certa (4,0; −3,0; −8,0), a digitação fica destravada e O/P/S/W travadas, a aba protegida, CEQ_ALTERADO na trilha, Z3 "⚠", 25 colunas, Z1 intacto | PASS | PASS |
| D3 (×3) | A linha sem data fica realçada **na própria linha** (DisplayFormat; a linha de cima com analito sem data também, e a linha-fantasma sem analito não) e o realce some com a data. A validação recusa a data de hoje + 5 e aceita hoje (`Validation.Value`). A linha nova tem validação de data até `=HOJE()`. O texto aparece como 04/12/2026 | PASS | PASS |
| D3z (×3) | Z5 conta "N resultado(s) sem data": +1 sem a data, volta com a data | PASS | PASS |
| D4a | O botão Consolidar (`mEQA.AtualizarEQABase`) leva as 3 linhas à EQA_Base com o provedor da aba, o canônico, o status (Insatisfatório = NAO ACEITO), Uso SIM e o bias | PASS | PASS |
| D4b | Estatística G, T, AC, AD, H e L do analito = oráculo (CAP); nenhum outro analito muda | PASS (Proteína total: G 3,5345, N 16, 4 rodadas) | PASS (WBC, 3 níveis) |
| D5a | Trocar o eqProvedor global (Estatística) não muda viés, ET nem Sigma de nenhum analito | PASS | PASS |
| D5b | Painel M4 CAP → Controllab: AR do analito = Controllab, M4 volta à fórmula, PROVEDOR_ALTERADO; G 5,5, T −5,5, N 2, 1 rodada, H e L = oráculo; nenhum outro analito e nenhuma outra AR mudam | PASS | PASS |
| D5c | Hema: Delete, "XYZ" e "controllab" na M4 não gravam (AR mantida, M4 volta à fórmula, sem trilha) e a Estatística não muda | n/a (BK-43) | PASS |
| D5d | Voltar a M4 para CAP restaura a Estatística inteira (A:AU) | PASS | PASS |
| F1 (×3) | Fórmulas de apoio S..X da linha digitada, da anterior e da nova apontam para a própria linha | **FAIL** | **FAIL** |
| F2 | EQA.Controllab_Resumo lista a rodada digitada (2 amostras); EQA.Controllab_Desvios lista a amostra Insatisfatória | **FAIL** (Resumo; Desvios OK) | **FAIL** (idem) |
| F3 | Ampliação: a linha gravada pela janela (`SalvarCEQ`) tem o S na própria linha | **FAIL** | **FAIL** |

Preparação (P01): na cópia, o mapa W:Y da EQA_Base **não tinha nenhuma entrada do Controllab** nos dois produtos (só CAP:
37 na Bio, 31 na Hema). O teste criou uma, como o ADM faria: `Controllab | TQA52 <analito> | <analito>`. Ver T52-2.

## Falhas e ressalvas

### T52-1 (P2 sugerido): fórmulas de apoio S..X deslocadas; a rodada digitada some do Resumo

**Evidência.** Antes da 52 (produção 51), a linha 2 do Controllab tinha `COUNTIFS($W$2:$W2,…)`. Na produção 52:

- Controllab linha 2 → `$W$2:$W3`; linha 3 → `$W$2:$W4`;
- CAP linha 546 (Bio) e 466 (Hema) → `$W$2:$W547` e `$W$2:$W467`.

A cada linha que a digitação direta acrescenta, o deslocamento cresce. Depois de 3 linhas no Controllab, a linha 4 tem
`COUNTIFS($W$2:$W7…)` e `COUNTIF($B$2:$B7,$B4)`, e a linha nova (5) tem `$W$2:$W8`.

**Efeito medido.** Duas amostras da mesma rodada (`TQA52 C1`) deixam o `ordem_rodada` (T) vazio nas duas linhas, porque
o COUNTIF passa a ver a outra linha. A rodada **não aparece** na EQA.Controllab_Resumo, que lista as rodadas por
`MATCH(1, T)`, nos dois produtos. No CAP acontece o mesmo assim que a 2ª amostra de uma rodada nova for digitada. O
`ordem_desvio` (S) também conta linhas à frente, e a numeração da aba de desvios pode pular ou repetir quando houver mais
de um NAO ACEITO perto. A janela (`SalvarCEQ`) gravou na linha 2 (a linha-fantasma que só tem o Provedor) e herdou a
fórmula deslocada (`$W$2:$W5`).

**O que não é afetado.** O Bias% e o |Bias|% (O/P usam só a própria linha), a EQA_Base (lê A..R), o viés, ET, Sigma e a
incerteza. D4b e D5b passaram contra o oráculo.

**Causa provável.** `src/comum/mCEQForm.bas`, `AcrescentarLinhaCEQ`, linhas ~692–721:

- `lo.ListRows.Add` acrescenta a linha no fim da tabela, e o Excel estende as referências mistas `$W$2:$Wn` das colunas
  calculadas que terminam na borda;
- depois, o `FormulaR1C1` da linha de cima, já deslocada, é copiado para a nova.

O instalador da 52 fez o mesmo ao criar a linha vazia (é por isso que a produção já está deslocada).

**Classificação.** P2: é integridade de um relatório derivado (Resumo e desvios do CEQ). Não é cálculo estatístico. A
correção é objetiva e de baixo risco:

- regravar S..X da linha nova e da de cima com o modelo canônico depois do `ListRows.Add`;
- reparar uma vez as linhas já deslocadas na produção (Bio CAP 546; Hema CAP 466; Controllab 2–3 nos dois).

A fórmula do viés não muda. Vale corrigir antes de o laboratório digitar várias rodadas.

**Teste proposto.** `qa_adr107` D08: "S..X da linha digitada, da anterior e da nova apontam para a própria linha; rodada
com 2 amostras digitadas aparece na EQA.<provedor>_Resumo; NAO ACEITO numerado em sequência na aba de desvios". Base:
`repro_e52_adr107.py` F1, F2 e F3.

### T52-2 (P2 sugerido, configuração): sem nenhum nome do Controllab no mapa de analitos

Na produção 52, o mapa W:Y da EQA_Base tem só nomes do CAP (Bio 37, Hema 31). Um resultado do Controllab digitado hoje
entra na EQA_Base **sem analito canônico** e não alimenta nenhum analito. Se o profissional escolher Controllab na M4, o
viés fica "SEM EP". O mecanismo funciona: com uma linha de mapa, D5b deu o viés exato. O `qa_adr107` D04/D05 não pega
isso, porque usa um nome Controllab não mapeado e confere só a chegada à base.

Isto não é defeito do código, é dado de configuração. Antes do primeiro uso do Controllab, o ADM precisa preencher o mapa
(nome do Controllab → analito). Isso deve ir para o GUIA_DE_USO, ou para um aviso na janela ou no Z3 ("N linha(s) sem
analito canônico"). Decisão do release manager.

### Observações P3 (backlog)

- **P3-a:** o "sem teto" vale para a consolidação e para o mCEQ. Continuam limitados à linha 5001:
  - Resumo e desvios (`$B$2:$B$5001`, `$T$2:$T$5001`, `$S$2:$S$5001`);
  - a validação que barra a digitação em O:P e S:X (`O2:P5001 S2:X5001`);
  - as regras de formato da Avaliação e da barra de |Bias| (`L2:L2001`, `P2:P2001`).

  Hoje as tabelas têm 547 (Bio) e 467 (Hema) linhas.
- **P3-b:** na M4 da Hema, "controllab" (minúsculas) volta ao valor gravado sem mensagem. Pela lista não acontece.

## Entrega 51: o que sustentou o veredito

- **ADR-105:** qa_adr105 14/0 nos dois. A edição pela Estatística (T07, T08, T09, T11, T13) e o tempo (T14) passaram; o
  R00 do qa_rodadas_cv contra a 51 deu 0 diferença.
- **ADR-106:** qa_alvos_manual A03 PASS nos dois (sem De, sem Até e "vários analitos" sem Até: erro e nada gravado).
- **T50-2:** qa_adr104 E06 PASS nos dois (o topo do Painel segue a ESPQ FONTE na ida e na volta, sem ATUALIZAR).
  **T50-1:** I02 PASS nos dois (fumaça do 078 com o Painel em analito sem especificação).
- **Data das linhas novas:** qa_adr094 F02 PASS e qa_adr087 R02 PASS nos dois.

## Efeitos colaterais

Fora o T52-1, nenhum. Viés, ET e Sigma de todos os outros analitos ficaram iguais nas trocas de provedor e de eqProvedor.
A Estatística volta inteira ao estado anterior. Proteção TRAVADO nos dois. A produção não foi aberta, e os sha conferem.
