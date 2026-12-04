# Relatório de release — QC_INI, entregas 51, 52 e 53 (04/12/2026)

Emitido pelo `qc-release-manager` (`/qc-release`, etapa 7). Nenhum Excel foi aberto e nenhum código foi alterado.

**Fontes lidas:** `QC_RELEASE_STATUS.md`, `BACKLOG_POS_RELEASE.md`, `MANIFESTO_PRODUCAO.md`, `ADR-107.md`,
`2026-12-04_TESTER_entregas51_52.md` e o `git log` até `e6cab29`. Os números do gate 53 foram conferidos pela sessão
principal (logs não versionados, sha256 por `Get-FileHash` às 20:25 de 04/12) e estão repetidos aqui como ela os passou.

## 1. O que foi corrigido / entregue

| Entrega | Item | Tipo | Situação |
|---|---|---|---|
| 51 | ADR-105: filtro único Painel = Estatística ("Ano inteiro") | pedido do usuário | em produção, VALIDADA (Tester) |
| 51 | ADR-106: De/Até obrigatórios para gravar alvos | pedido do usuário | em produção, VALIDADA (Tester) |
| 51 | T50-1: fumaça do `instalar_adr078.py` lia J em vez do status | P2, automação | em produção, VALIDADA (I02 nos dois) |
| 51 | T50-2: topo do Painel defasado depois de mudar a ESPQ FONTE | P2, tela | em produção, VALIDADA (E06 nos dois) |
| 51 | F02: DATA de linha nova em m/d/yyyy (`tblCQ_Final`, `tblDB_Recebimento`); R02 da aba Registros | P2, apresentação | em produção, VALIDADA (qa_adr094 F02, qa_adr087 R02) |
| 52 | ADR-107: CEQ digitado nas abas por todo usuário logado, Data obrigatória, sem teto de linhas, provedor por analito na Hema | exceção de escopo do dono do produto | em produção, VALIDADA COM RESSALVAS (T52-1, T52-2) |
| 53 | T52-1: `ListRows.Add` deslocava as faixas acumuladas R2C:RC das colunas S..X do CEQ (a rodada sumia do Resumo; numeração de desvios podia pular) | P2, integridade de relatório derivado | corrigido (`mCEQForm.RepararFormulasCEQ`; reparo no `instalar_adr107.py`; caso D08); em produção desde 04/12 |

Nenhuma fórmula estatística mudou nas três entregas: viés, ET, Sigma, incerteza, Westgard e LJ inalterados (ADR-107,
"O que muda e o que não muda"; Tester: D4b e D5b = oráculo; R00 do qa_rodadas_cv 0 diferença contra a 51).

## 2. Testes executados

- **Gate 51** (03/12 → 04/12, cópia limpa de `618651b`, `--direcionada` + 12 `--com`, MODO_FONTE=SEAC): 30 suítes por produto.
- **Gate 52** (04/12, código `70f698b`, `--direcionada` + 16 `--com`): 32 suítes por produto; Hema refeito depois do G03.
- **Tester VALIDAR** (04/12, 13:20–14:20, cópias da produção 52, `repro_e52_adr107.py` com oráculo próprio + regressão
  por `rodar_suites.py`). Cobre a 51 e a 52; **não cobre a 53**.
- **T52-1 em cópia da produção 52, antes do gate 53:** qa_adr107, qa_fluxo_ceq, qa_rodadas_cv e qa_adr089 nos dois
  produtos; reinstalação do 107.
- **Gate 53** (04/12, cópia limpa por `git archive` de `e6cab29`, `entregar.py Bioquimica Hematologia --modo SEAC
  --direcionada` + 15 `--com`): 37 instaladores e 32 suítes por produto.

## 3. O que passou

**Gate 53:** os 37 instaladores OK e blindagem TRAVADO (42 abas, só a Login visível) nos dois. 32/32 suítes OK por
produto, 0 FAIL.

| Suíte | Bio | Hema | Suíte | Bio | Hema |
|---|---|---|---|---|---|
| qa_seguranca | OK | OK | qa_desempenho | 5/0 | 5/0 |
| qa_alvos_manual | 35/0 | 35/0 | qa_final | 29/0 | 29/0 |
| qa_lotes_limites | 8/0 | 8/0 | qa_etl | 64/0 | 63/0 |
| qa_blocos_lote | 14/0 | 14/0 | qa_rodadas_cv | 12/0 | 12/0 |
| qa_linhas_alvo | 10/0 | 10/0 | qa_migracao_adr070 | 2/0 | 2/0 |
| qa_varredura_lotes | 4/0 | 4/0 | qa_sync | OK | OK |
| qa_troca_lote | 3/0 | 3/0 | qa_adr085 | 15/0 | 15/0 |
| qa_lotes_auto | 14/0 | 14/0 | qa_adr086 | 11/0 | 11/0 |
| qa_westgard_sequencia | 29/0 | 29/0 | qa_adr088 | 16/0 | 14/0 |
| qa_graficos | 8/0 | 8/0 | qa_adr089 | 10/0 | 10/0 |
| qa_adr090 | 21/0 | 23/0 | qa_adr092 | 7/0 | 7/0 |
| qa_adr103 | 21/0 | 21/0 | qa_adr094 | 7/0 | 7/0 |
| qa_adr104 | 13/0 | 13/0 | qa_adr095 | 10/0 | 8/0 |
| qa_adr105 | 14/0 | 14/0 | qa_adr097 | 29/0 | 30/0 |
| qa_adr107 (com D08) | 9/0 | 10/0 | qa_fluxo_manual | 19/0 | 19/0 |
| qa_incerteza | 15/0 | 16/0 | qa_fluxo_ceq | 13/0, 1 ALERTA (OC-0069) | 13/0, 1 ALERTA (OC-0069) |

**T52-1 em cópia da produção 52:** qa_adr107 Bio 9/0, Hema 10/0; qa_fluxo_ceq 13/0; qa_rodadas_cv 12/0; qa_adr089 10/0
nos dois. O instalador reparou 15 fórmulas por produto (5 CAP + 10 Controllab); reinstalar dá 0 mudança.

**Tester VALIDAR:**

| Entrega | Bio | Hema |
|---|---|---|
| 51 (ADR-105, ADR-106, T50-1, T50-2, F02) | VALIDADA | VALIDADA |
| 52 (ADR-107) | VALIDADA COM RESSALVAS (T52-1, T52-2) | VALIDADA COM RESSALVAS (T52-1, T52-2) |

Regressão do Tester: Bio 135 PASS / 1 FAIL (qa_adr087 V02 = BK-38, conhecido), Hema 137 PASS / 0 FAIL. Comparação 51 × 52
(valores gravados): 0 diferença em 1.040 células (Bio) e 920 (Hema). qa_rodadas_cv contra a produção 51: R00 0 diferença
em 2.100 (Bio) e 2.784 células (Hema). Viés, ET e Sigma = oráculo nos dois provedores (D4b, D5b, D5d). Os 10 FAIL do
`repro_e52_adr107.py` (F1, F2, F3) eram todos o T52-1, corrigido na 53.

**Desde a 51:** a reinstalação com a opção "Sem especificação" salva passou na cadeia completa nos dois produtos (03/12),
o que fecha o item 4 da 50.

## 4. O que não foi feito e por quê

| Item | Motivo |
|---|---|
| ATUALIZAR DADOS na produção com a 53 | **feito depois deste relatório**, em 04/12 às 20:28–20:30 por `aplicar_atualizar.py` (Bio +1.113 ATIVO, sha `a72a6143…`; Hema +961 ATIVO, sha `c117cfe1…`; blindagem TRAVADO; ver MANIFESTO) |
| Tester VALIDAR independente da 53 | a correção é só das colunas de apoio S..X do CEQ; coberta pelo D08, pelas suítes do CEQ e pelo gate. Não há validação independente dela |
| F1–F3 do `repro_e52_adr107.py` sobre a 53 | não reexecutados pelo Tester; o D08 cobre o F1/F2 (2ª amostra da mesma rodada, `ordem_rodada` = oráculo da coluna B) |
| qa_adr087 no gate 53 | não está na lista do gate; o V02 da Bio é o BK-38 (posição de botão, desde a 48) |
| Mapa do Controllab na EQA_Base (T52-2) | dado de configuração do laboratório: cabe ao ADM |
| Aparência na tela | política sem captura de tela; fica com o usuário |
| Senhas das abas e repositório privado (OC-0067/BK-05) | decisão do usuário de 03/12: na conclusão do projeto |
| Aprovação do RT e da qualidade | etapa humana documentada |

## 5. Problemas remanescentes: nenhum P0 ou P1 conhecido

| ID | Componente | Evidência | Prior. | Correção mínima | Teste que prova |
|---|---|---|---|---|---|
| T52-2 | mapa W:Y da `EQA_Base` | Tester P01: só nomes do CAP (Bio 37, Hema 31), nenhum do Controllab; resultado Controllab entra sem analito canônico e o viés fica "SEM EP" | P2, configuração | **o ADM preenche os nomes do Controllab no mapa W:Y antes de usar esse provedor** (GUIA_DE_USO §5); aviso no Painel = BK-46 | D5b do Tester (com 1 linha de mapa, viés = oráculo) |
| BK-38 | `instalar_adr102.py` (botão `adr102_liberar`, Painel da Bio) | qa_adr087 V02: botão ~4 pt sobre o texto da linha 110; desde a 48 | P3, visual | backlog | qa_adr087 V02 |
| BK-37 | `mBI.bas` (BiasEQ "SIGNED" sem provedor/rodada) | levantamento de 03/12 (C52-7) | P2 até medir; critério estatístico | aguarda autorização do usuário, ADR e oráculo (decisão 6 do ADR-107: não corrigir agora) | a definir |
| OC-0069 | qa_fluxo_ceq F12 | 1 ALERTA nos dois produtos, conhecido desde a validação da 46 (Tester 24/11; RELEASE 47) | conhecido | BK-06 | qa_fluxo_ceq F12 |

**T52-1 não é mais pendência:** corrigido na 53, com D08 e gate 32/32. Ressalva: não teve Tester independente.

## 6. Adiados / backlog

Acréscimos deste ciclo: BK-39 a BK-43 (revisão independente da 52) e BK-44 a BK-46 (Tester 04/12; BK-46 = aviso do mapa
Controllab). Continuam: BK-37 (BI, critério estatístico, aguarda autorização), BK-38 (V02 da Bio), BK-05 (senha das
abas, na conclusão). Nada novo adiado por este relatório.

## 7. Status final

| Critério do gate | Estado |
|---|---|
| Funções essenciais e fluxos principais (CIQ automático e manual, CEQ, inativação, lotes, Painel, Liberação) | atendido: gate 53, 32/32 por produto, 0 FAIL |
| Cálculos e regras = oráculo | atendido: Tester D4b/D5b/D5d (viés, ET, Sigma, CAP e Controllab); qa_alvos_manual 35/0; nenhuma fórmula estatística mudou |
| Recebimento / ATUALIZAR / integração | atendido **em cópia** (qa_sync OK, qa_etl 64/0 e 63/0, qa_migracao_adr070 2/0); ATUALIZAR na produção feito em 04/12 (adendo) |
| Fluxo de dados íntegro | atendido: 51 × 52 0 diferença; R00 0 diferença; T52-1 corrigido |
| 0 P0 e 0 P1 conhecidos | atendido |
| Sem regressão crítica | atendido; único FAIL da regressão do Tester é o BK-38 (anterior, P3) |
| Proteção e recuperação | atendido: TRAVADO (42 abas, só Login) nos dois; backups e sha no MANIFESTO |
| Documentação e limitações | atendido: ADR-105/106/107, GUIA §5 (mapa Controllab), MANIFESTO, STATUS, este relatório |

**QC_INI — RELEASE CANDIDATE APROVADO PARA ENTREGA** (entregas 51, 52 e 53, release técnica do código, **com ressalvas**)

1. **T52-2:** antes de usar o Controllab como provedor de um analito, o ADM precisa preencher os nomes do Controllab no
   mapa W:Y da `EQA_Base`. Sem isso, o viés desse analito fica "SEM EP" (BK-46 para o aviso).
2. ~~ATUALIZAR DADOS na produção~~ **feito** em 04/12 às 20:28–20:30 por `aplicar_atualizar.py` (Bio +1.113 ATIVO, sha `a72a6143…`; Hema +961 ATIVO, sha `c117cfe1…`; blindagem TRAVADO; ver MANIFESTO).
3. A correção da 53 (T52-1) está provada pelas suítes, pelo D08 e pelo gate, **sem Tester VALIDAR independente**.
4. BK-38 (visual, Bio) e BK-37 (BI, critério estatístico, aguarda autorização) seguem abertos.
5. Senhas das abas e repositório privado: com o usuário, na conclusão do projeto.
6. Não é aprovação institucional nem regulatória: a do RT e da qualidade é etapa humana documentada.

## 8. Versão recomendada

**Entrega 53**, código no commit `e6cab29`. A 52 tem o T52-1 (Resumo do CEQ perde a rodada); não voltar a ela.

| Produto | Em produção desde | Bytes | sha256 | Backup (anterior) |
|---|---|---|---|---|
| QC_Bioquimica.xlsm | 04/12 (backup 17:28) | 36.849.937 | `9c0f1548f2393ab4d334fee3674545fdd5656b0a8e277501ec088693bd90dc93` | `_backup_pre_integracao_2026-12-04_1728` (`b8f4d60a…`) |
| QC_Hematologia.xlsm | 04/12 (backup 20:25) | 41.115.782 | `12c1b068caf64d64f0b6782832db2360beb0d2f3a0410cc224130c17a1c7e016` | `_backup_pre_integracao_2026-12-04_2025` (`dbba008d…`) |

sha conferido às 20:25 de 04/12. Ele muda na primeira gravação pela rotina, o que é esperado. Restaurar o backup descarta
o que tiver sido gravado depois da troca.

## Adendo (04/12/2026, sessão principal)

ATUALIZAR DADOS na produção em 04/12 às 20:28–20:30 por `aplicar_atualizar.py` (Bio +1.113 ATIVO, sha `a72a6143…`; Hema +961 ATIVO, sha `c117cfe1…`; blindagem TRAVADO; ver MANIFESTO). Bio: os 4 erros de governança da QA_INTEGRACAO são os mesmos das execuções de 24 a 27/11 (dados antigos, não da 53). Nenhum Excel aberto pelo script ficou rodando.
