# Relatório de release — QC_INI, entrega 50 / ADR-104 (03/12/2026)

Emitido pelo `qc-release-manager` (`/qc-release`, etapa 7). Nenhum Excel foi aberto e nenhum código foi alterado.

**Fontes lidas:** logs de `_entrega_2026-12-02_1049` (não versionados), `MANIFESTO_PRODUCAO.md`,
`2026-12-03_TESTER_entrega50.md` com os logs do Tester, a medição A/B de desempenho e o `git diff` das correções para a 51.
**Conferido agora:** sha256 das três planilhas de produção e dos dois backups.

## 1. O que foi corrigido / entregue

| Item (ADR-104) | Tipo | Situação |
|---|---|---|
| Plano de CQ nas fronteiras: 4,00 = Marginal, 5,00 = Bom | P1, decisão do usuário (opção A) | em produção, validado |
| "Insatisfatório" no retorno do Sigma | P2, só rótulo | em produção, validado |
| ESPQ FONTE "Sem especificação do CLIA ou VB" | escopo novo autorizado pelo usuário | em produção, **validado em parte** (T50-2) |
| D-50-1: fumaça do `instalar_adr068.py` aceita a opção nova (`af0ec96`) | P2, automação | o passo 068 passou no Tester; a reinstalação ainda para no 078 (T50-1) |
| D-50-2: GUIA com a opção nova e as 5 faixas (`af0ec96`) | P2, documentação | resolvido; o único "Inaceitável" que resta é a avaliação do CEQ, permitida |
| D-50-3: planilhas `.xlsm` e CSV com dados do laboratório fora do índice do git (`43b1b11`) | P2, repositório | nenhum `.xlsm` rastreado; o **histórico ainda os contém** |
| `instalar_adr101.py`: uma linha por vez nas células mescladas (`d01bc76`) | P1, automação | corrigido; parou o gate em 02/12 com a produção intacta |

O cálculo do Sigma e as regras que o motor executa não mudaram. Em 4,00 e 5,00 exatos, o N e o run size **recomendados**
acompanham a faixa nova, como consequência da opção A.

## 2. Testes executados

- **Gate direcionado, 23 suítes por produto.** Não foi uma execução única:
  - Os instaladores até o `adr099` rodaram antes da parada no `adr101`; do `adr101` em diante, com `d01bc76`.
    Entre `6798c55` e `d01bc76` só mudaram a fumaça do 068, os instaladores 101 e 104 e documentos.
  - Bioquímica: 22 suítes em 02/12 e qa_desempenho em 03/12. Hematologia: 19 em 02/12 e 4 em 03/12, depois da queda do PC.
- **Tester, modo VALIDAR** (scripts próprios, só em cópias), sobre os mesmos arquivos que estão em produção.
- **Medição A/B de desempenho da Bioquímica**, 49 × 50, 3 execuções de cada.

## 3. O que passou

- **Suítes:** 23/23 com OK nos dois produtos. O `trocar_producao.py` exigiu as 23 antes de cada troca.

| Suíte | Bio | Hema | Suíte | Bio | Hema |
|---|---|---|---|---|---|
| qa_seguranca | 20/0 | 20/0 | qa_adr104 | 10/0 | 10/0 |
| qa_alvos_manual | 35/0 | 35/0 | qa_incerteza | 15/0 | 16/0 |
| qa_lotes_limites | 8/0 | 8/0 | qa_desempenho | 5/0 (3ª tentativa) | 5/0 |
| qa_blocos_lote | 14/0 | 14/0 | qa_final | 29/0 | 29/0 |
| qa_linhas_alvo | 10/0 | 10/0 | qa_etl | 64/0 | 63/0 |
| qa_varredura_lotes | 4/0 | 4/0 | qa_rodadas_cv | 12/0 | 12/0 |
| qa_troca_lote | 3/0 | 3/0 | qa_migracao_adr070 | 2/0 | 2/0 |
| qa_lotes_auto | 14/0 | 14/0 | qa_sync | PASS | PASS |
| qa_westgard_sequencia | 29/0 | 29/0 | qa_adr085 | 15/0 | 15/0 |
| qa_graficos | 8/0 | 8/0 | qa_adr088 | 16/0 | 14/0 |
| qa_adr090 | 21/0 | 23/0 | qa_adr095 | 10/0 | 8/0 |
| qa_adr103 | 21/0 | 21/0 | | | |

- **Tester:**

| Item | Bio | Hema |
|---|---|---|
| 1. Plano nas fronteiras e Sigma inalterado (23 pontos, oráculo próprio) | VALIDADA | VALIDADA |
| 2. Nenhum "Inadequado/Ruim/Inaceitável" no retorno do Sigma | VALIDADA | VALIDADA |
| 3. "Sem especificação do CLIA ou VB" | **NAO_VALIDADA** (só o topo do Painel) | **NAO_VALIDADA** (só o topo do Painel) |
| 4. Reinstalação com a opção salva | **NAO_VALIDADA** (078) | **NAO_VALIDADA** (078) |
| 5. Nenhum ETp cadastrado mudou | VALIDADA | VALIDADA |

  `repro_e50.py`: Bio 29 PASS / 3 FAIL; Hema 28 PASS / 2 FAIL. Os 5 FAIL são o T50-2.

- **Desempenho da Bioquímica: ressalva.** A suíte falhou em 02/12 (mediana 1.016 ms) e em 03/12 às 08:09 (mediana 324 ms
  e **1ª troca em 2.331 ms, teto 600**) e passou às 09:07 (212 ms; 1ª troca 459 ms). Na medição A/B, a 50 ficou dentro dos
  tetos nas 3 execuções (medianas 235, 282 e 225 ms) e a 49 em 2 de 3 (208, 212 e 257 ms; um máximo de 628 ms). A
  classificação "ambiente" se sustenta, mas a amostra é pequena e a 50 pode ser um pouco mais lenta. O teto é 300 ms.

## 4. O que não foi feito e por quê

| Item | Motivo |
|---|---|
| ATUALIZAR DADOS na produção com a 50 | às 10:46 de 03/12 os arquivos ainda tinham o sha da troca, ou seja, nada foi gravado neles depois. Em cópia: qa_sync e qa_etl OK |
| Cadeia inteira de reinstalação com a opção salva | o T50-1 impede. Na Hema, 34 de 35 passos OK com o 078 pulado; na Bio, só a cadeia curta e o 078 à parte |
| MODO_FONTE / DB_SEAC no teste do Tester | exige o DB_SEAC |
| Opção em mais de um analito; exportação do BI com a opção | não executado |
| Aparência na tela | política sem captura de tela; fica com o usuário |
| Correções de T50-1 e T50-2 | código escrito para a 51, **não validado no Excel** |
| Aprovação do RT e da qualidade | etapa humana documentada |

## 5. Problemas remanescentes: nenhum P0 ou P1 conhecido

| ID | Componente | Evidência | Prior. | Correção mínima | Teste que prova |
|---|---|---|---|---|---|
| T50-1 | `instalar_adr078.py:485` (fumaça) | `ctl078_*.log`: "status vazio" nos dois produtos; na Hema, para sem mudar nada, com o Painel em RDW-CV | **P2**, corrigir na 51 | ler o status por `painel_layout.status_nivel` | I02 e a cadeia inteira com a opção salva |
| T50-2 | `mEstatistica` (`mAnal`) e `Especificacoes.cls` | `repro_e50_*.log`, casos 3.4, 3.5a e 3.6a | **P2**, corrigir na 51 | descartar `mAnal` e refazer o topo do Painel quando a aba Especificações muda | E06 e os casos do Tester |
| T50-3 | comparação do Sigma em 4 e 5, VBA × Excel | 1 a 4 ulp acima da fronteira; em ±1e-6 está certo | **P3**, teórico | nenhuma agora | BK-36 |

**T50-1 não é P1:** nada é salvo, a produção fica intacta, o uso diário não é afetado e há contorno (salvar com o Painel em
um analito com ETp). Mas bloqueia a entrega seguinte e já ocorre sem a opção nova; por isso não vai para o backlog.

**T50-2 não é P0/P1:** a Estatística (ETp, Sigma, classe, plano) fica certa, e nenhum dado gravado nem regra executada muda.
O que erra é o topo do Painel: mostra um ETp antigo ou, na volta, Sigma "-" e nenhuma regra iluminada. O recálculo completo
corrige, e o mecanismo já existia na 49. **É o P2 mais sensível, porque mostra um número desatualizado na tela de rotina.**
Se alguém reproduzir com Sigma numérico errado, ou depois de ATUALIZAR DADOS, reclassificar para P0.

### A correção cabe na 51? Sim, as duas (diff revisado por leitura)

**T50-1:** uma linha, só leitura, com função que já é usada no mesmo arquivo. Risco baixo. A linha 537 ainda escreve J no
texto do log; não afeta o resultado.

**T50-2:** pequena, igual nos dois produtos, sem mudar fórmula. `GarantirDB` relê só o retrato das especificações, e todo
leitor de `mAnal` passa por ela. `lint_vba.py`: OK. Três efeitos a conferir no teste:
1. O evento dispara com **qualquer** edição da aba fora de E4:J43, inclusive a biblioteca anual e, na Bioquímica, o programa
   do CEQ (coluna AR). Cada edição passa a ter um recálculo curto; medir o tempo.
2. Macro que grava na planilha apaga o histórico do Excel: o **Ctrl+Z** deve deixar de funcionar nessas células. Se
   confirmado, registrar no GUIA.
3. Com o Excel não interativo, o erro de `EspecificacaoMudou` é silencioso. O teste precisa conferir valores, não a ausência
   de mensagem.

**Lacunas dos testes novos** (a cobrir pelo Tester na 51):
- O E06 não troca de analito no meio e não abre um arquivo **já salvo** com a opção; não testa CLIA → FAB → CLIA nem
  CLIA → VB (Hema).
- O I02 chama só a fumaça do 078, não a cadeia inteira (BK-33 continua aberto).

## 6. Adiados / backlog

Acréscimo deste ciclo: **BK-36** (T50-3). O BK-33 foi ajustado: o I02 cobre só a fumaça do 078. BK-32, BK-34 e BK-35 já
estavam registrados. Senha das abas e repositório (OC-0067/BK-05): decisão do usuário de 03/12, tratar na conclusão.

## 7. Status final

| Critério do gate | Estado |
|---|---|
| Funções essenciais e fluxos principais | atendido (23/23 por produto, em cópia) |
| Cálculos e regras = oráculo | atendido (Tester, itens 1 e 5; suítes) |
| Recebimento / ATUALIZAR / integração | atendido **em cópia**; falta observar na produção |
| 0 P0 e 0 P1 conhecidos | atendido. O P1 proposto do ETp "CLIA" deixou de ser pendência do sistema por decisão do usuário (02/12) e fica com os profissionais |
| Sem regressão crítica | atendido; T50-1 e T50-2 já existiam antes da 50 |
| Proteção e recuperação | atendido (TRAVADO nos dois; sha dos backups conferido) |
| Documentação e limitações | atendido (ADR-104, GUIA, MANIFESTO, STATUS, este relatório) |

**QC_INI — RELEASE CANDIDATE APROVADO PARA ENTREGA** (entrega 50, release técnica do código, **com ressalvas**)

1. Os itens 3 e 4 **não estão validados por completo**. A aprovação não os declara validados.
2. Até a 51: **clicar em ATUALIZAR DADOS depois de mudar a ESPQ FONTE** ou a biblioteca de especificações. Antes de qualquer
   reinstalação com o 078 antigo, salvar com o Painel em um analito com ETp.
3. Esta aprovação não vale para a 51 (ADR-105, ADR-106 e T50-*), que exige gate e Tester próprios.
4. Não é aprovação institucional nem regulatória: essa é do RT e da qualidade.

## 8. Versão recomendada

**Entrega 50**, produto no commit `d01bc76`. Não há motivo para voltar à 49: ela tem os mesmos dois defeitos.

| Produto | Em produção desde | sha256 | Backup da 49 |
|---|---|---|---|
| QC_Hematologia.xlsm | 03/12 08:54 | `adb085090ae6dc0c5ba28ac1862bf68dc6c607a0589ca1ef0d1c0e4fac39c46d` | `_backup_pre_integracao_2026-12-03_0854` (`b8c501144f1c8e0f…`) |
| QC_Bioquimica.xlsm | 03/12 09:07 | `140f4e0754ef7341109c918c51a55bdbf6188fd868a86dab0c5ea2cd28b51b82` | `_backup_pre_integracao_2026-12-03_0907` (`0e600d2fd263a855…`) |

O sha muda na primeira gravação pela rotina, o que é esperado. Restaurar o backup descarta o que tiver sido gravado depois
da troca.
