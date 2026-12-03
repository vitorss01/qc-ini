# QC_RELEASE_STATUS — QC_INI

Documento de acompanhamento do fechamento de versão. **Ler no início de toda sessão; atualizar no fim.** Mantido pelo
`qc-release-manager` (`.claude/agents/qc-release-manager.md`, procedimento `/qc-release`).

## Release: entrega 50 (ADR-104) — EM ANDAMENTO, SEM APROVAÇÃO (atualizado em 02/12/2026)

**Fase:** ETAPA 6 (validação integrada). Código no commit `6798c55` (pai `fdafbec`). O gate dos dois produtos está rodando
(`_entrega_2026-12-02_1049`, `--direcionada`, 23 suítes). **Pendentes: o resultado do gate e a validação do Tester.** Bio e
Hema continuam na entrega 49 até a troca. Nada aqui declara a entrega 50 aprovada.

Mudança de escopo decidida pelo dono em 02/12/2026, durante o freeze (ADR-104):

| Mudança | Classificação | Motivo |
|---|---|---|
| Plano de CQ nas fronteiras da classe: 4,00 = Marginal, 5,00 = Bom (opção A) | P1, corrigida no código | classe e regra sugerida divergiam no mesmo Sigma; decisão de regra do dono, com oráculo próprio no qa_adr104 |
| "Insatisfatório" no retorno do Sigma (Bio, Hema, Imunologia) | P2, corrigida no código | só rótulo; nenhum cálculo |
| ESPQ FONTE "Sem especificação do CLIA ou VB" | escopo novo autorizado (seria P3) | escolha do profissional; nenhum analito muda na instalação |

As regras que o motor executa, o cálculo do Sigma, o N e o run size não mudam.

**Evidência até agora:** qa_adr104 10 PASS / 0 FAIL em cópia, nos dois produtos (informado pelo Claude principal; o release
manager não reexecutou). Revisão do diff e da cadeia do `entregar.py` pelo release manager, só por leitura de código.

**Base em produção:**

| Produto | Estado | sha256 | Backup anterior |
|---|---|---|---|
| Imunologia | ADR-104 §2 (só rótulo), desde 02/12 10:48, por `imuno_insatisfatorio.py` | `6bce246b711bd53a…` (1.655.134 bytes; conferido) | `_backup_pre_integracao_2026-12-02_1048` (sha `fd7631ea523ce551…`, conferido) |
| Hematologia | **entrega 50**, desde 03/12 08:54 (23/23; falta o Tester) | `adb085090ae6dc0c…` (41.017.207 bytes) | `_backup_pre_integracao_2026-12-03_0854` (conferido) |
| Bioquímica | **entrega 50**, desde 03/12 09:07 (23/23; falta o Tester) | `140f4e0754ef7341…` (36.715.364 bytes) | `_backup_pre_integracao_2026-12-03_0907` (conferido) |

### Resolvidas por decisão do usuário (02/12/2026)

- Plano de CQ em σ = 4,00 e 5,00: opção A, alinhar as fronteiras (em produção só depois do gate).
- Tarefa 5 "INADEQUADO": "Insatisfatório" em todas as exibições e arquivos de controle (Imunologia feita; Bio e Hema na 50).
- Cores da aba Analitos: mantidas as 3 cores (BK-27 sem execução prevista).
- Metas: não existe meta interna; só CLIA, variação biológica ou fabricante.
- Analito sem especificação (OC-0015, RDW e outros): o profissional escolhe a opção nova, depois da troca.

- **Tarde de 02/12 — ETp "CLIA":** as especificações de cada analito são responsabilidade do usuário (CLIA primeiro, VB em
  segundo; sem nenhuma, registrar "Sem especificação"). O sistema não corrige ETp. **O P1 de dado abaixo deixa de ser
  pendência do sistema** e fica como conferência dos profissionais (tabela no ADR-104 §5).
- **Analito sem especificação:** regras de controle definidas internamente pelo serviço (aviso do Painel ajustado).
- **Imunologia:** não mexer mais; escopo só Hematologia e Bioquímica (as "Faixas da Imunologia" abaixo ficam encerradas).
- **D-50-3:** `.xlsm` e CSV com dados do laboratório tirados do git (continuam no PC; `.gitignore`). O histórico ainda os
  contém: falta o usuário tornar o repositório privado e trocar as senhas.

### Gate de 02/12: 1ª tentativa parou no `adr101` (instalador, P1 de automação; produção intacta)

`ShrinkToFit` em J7:J8/J9 de uma vez juntava as células mescladas do ADR-103. Corrigido em `d01bc76` (uma linha por vez).
Retomada do `adr101` em diante na mesma pasta, com árvore limpa de `d01bc76` e as mesmas 23 suítes; a troca usa
`trocar_producao.py --direcionada`.

### 03/12: queda do PC, desempenho da Bio e revisão dos requisitos

- **Queda:** o PC desligou de forma inesperada em 02/12 à tarde (evento 41/6008). O gate parou na Hema com 19 de 23 suítes
  OK. Produção (49) e instalados conferidos por sha. Retomada: `retoma50b.py`, só as suítes sem OK.
- **qa_desempenho da Bio falhou 2 vezes** (mediana do spinner 1.016 ms em 02/12 e 324 ms em 03/12; teto 300; a 49 dava 210).
  **Classificado como ambiente** pela medição A/B (08:56–09:05, alternada, 3 de cada): a 50 passou 3/3 (medianas 235, 282,
  225 ms) e a 49 passou 2/3 (208, 212, 257; máximo 628 na falha). A 50 pode ser 15 a 25 ms mais lenta, dentro do teto
  (300). Suíte oficial repetida às 09:07: 5/0. O teto não mudou.
- **Requisitos do usuário:** `_arquitetura/agentes/relatorios/2026-12-03_REQUISITOS.md` (222 itens; 25 lacunas reais:
  4 P1 são as próprias entregas 50 e 51, 7 P2, 14 P3). Dois P2 entram na 51 pelo ADR-106 (datas obrigatórias para gravar
  alvos; segundos nas data-hora).
- O P1 de ETp "CLIA" abaixo está **encerrado para o sistema** (decisão da tarde de 02/12).

### Entrega 51 (ADR-105 e ADR-106): código escrito, NÃO executado no Excel, não commitado

Depois da troca da 50 e do Tester. Escolher só o Ano = "Ano inteiro": **confirmado pelo usuário em 03/12**.

**Senhas e repositório (decisão do usuário, 03/12):** "pode deixar assim como está sem senhas mesmo - quando concluir
colocaremos". OC-0067/BK-05 fica para a conclusão do projeto; não tratar antes nem perguntar de novo.

### Fila depois da 50: Estatística igual ao Painel (decisão do usuário, 02/12/2026) — histórico do pedido

"A estatística deverá refletir exatamente o que está no painel e portanto modificar o ano também"; executar no **final da
fila**, depois da troca da 50 e da validação do Tester. Autoriza mudar o filtro (seleção dos dados), não as fórmulas.
- **P1 proposto (Hema):** Painel no lote 625311 e Estatística em B3/D3 = 2025, sem dados desse lote; a tela sai vazia.
  Substitui a pendência "o usuário ajusta Ano De/Até para 2026" e amplia a OC-0048 (que só avisava).
- **Hoje:** a Hema lê anos inteiros de B3/D3 (`mEstatistica.AtualizarEstatisticaAba`); o Painel filtra por data em G3/G4.
  "Exatamente" inclui período parcial dentro do ano: trocar só o ano não basta nesse caso.
- **Conferir na Bio:** ela tem outra lógica (visão em B4, ano em D4, período em B5/D5, lote em H4).
- **Exige:** ADR-105, oráculo independente (n, média, DP e CV do Painel = Estatística, por nível), gate nos dois produtos.

### Pendências da entrega 50

- **P0:** nenhuma conhecida.
- **P1 proposto, de dado/critério (não é código; já existia antes da 50): ETp "CLIA" divergente do 42 CFR.** Tabela no
  ADR-104 §5, **aguardando autorização do usuário**; nada foi alterado. Nos 13 analitos da Bio o cadastro é mais largo
  que o percentual do CFR, o que tende a superestimar o Sigma e a sugerir menos regras (onde há limite absoluto, depende
  do nível). Em WBC e PLT (Hema, OC-0016) o cadastro é mais estreito. Antes de cadastrar, conferir a Bio na edição
  oficial. O gate exige 0 P1: a declaração de RC precisa da correção autorizada ou do aceite registrado como limitação.
- **P2, D-50-1:** em `instalar_adr068.py`, a `fumaca()` (linha 152) exige "-" também em X. Depois que alguém escolher
  "Sem especificação do CLIA ou VB", X mostra as regras, e a entrega seguinte para no passo `sem_etp` (sem tocar a
  produção). Não afeta o uso diário, nem o gate em curso se nenhum analito usa a opção. Correção mínima: a mesma exceção
  do I14 do `qa_incerteza.py`, depois que o gate terminar e antes da próxima entrega. Teste: em cópia com a 50 instalada e
  um analito com a opção, rodar a cadeia inteira (o I01 do qa_adr104 só chama `dependentes()`, não a `fumaca()`).
- **P2, D-50-2 (documentação):** `GUIA_DE_USO.md`, seção 4 (coluna S), sem a opção nova; linhas 299–312 ainda com
  "Ruim/Inaceitável" e 6 faixas (desatualizado desde o ADR-103).
- **P2, D-50-3 (repositório público):** `QC_Imunologia.xlsm` é rastreado pelo git e agora aparece modificado; há outros 4
  `.xlsm` antigos rastreados. **Não incluir a Imunologia no próximo commit** (não usar `git add -A` nem `commit -a`).
  Tirar do índice e tratar o histórico é decisão do usuário. A pasta `_backup_pre_inativacao_*` também não está no
  `.gitignore`.
- **Faixas da Imunologia:** seguem ≥ 6 / ≥ 4 / 3–4 / < 3 (σ = 4 é Bom; na regra institucional é Marginal). Adotar a regra
  inteira depende do usuário.
- **Ano da Estatística da Hema:** Ano De/Até em 2025 com o lote 625311 sem dados nesse ano; o usuário ajusta para 2026.
- Seguem valendo as demais pendências da seção da entrega 49.

### Próxima ação objetiva

Ler o resultado do gate (`%TEMP%\qcw\entrega50.log`). Se passar: registrar sha e backup no MANIFESTO e chamar o Tester. Se
uma suíte falhar: classificar antes de alterar qualquer coisa.

## Histórico: entrega 49 — em produção nos dois produtos desde 27/11/2026 (base atual até a troca da 50)

**Fase:** a ETAPA 7 está concluída. O relatório é
`_arquitetura/agentes/relatorios/2026-11-27_RELEASE_entrega49.md`. Veredito: **QC_INI — RELEASE CANDIDATE APROVADO
PARA ENTREGA** (release técnica do código). Bio trocada em 27/11 11:45 (gate refeito, 26/26).

A entrega 49 é o ADR-103, mudança de escopo autorizada pelo dono em 26/11 ("3. ok — pode!"):
1. regra institucional do Sigma, literal, 5 faixas (**σ = 4 é Marginal**, decisão do usuário);
2. "Aplicar a vários analitos" (`frmAlvosLote` + `AplicarAlvosVarios`, mesmo núcleo do botão de um);
3. Painel compacto (C4:D4 removido, H4:I4 mesclado, status por nível → coluna AB oculta, Classe Sigma em J);
4. tabela de digitação da bula em N114 + "TRANSFERIR VALORES PARA REFERÊNCIA INICIAL";
5. "INADEQUADO" (Bio Painel A57): nada alterado na 49; decidido em 02/12 (ADR-104, entrega 50).

BI fora (BK-26). Produto: `355781e`, `c8137a3`. Só testes: `eb13620`, `a5a263b`. MANIFESTO: `b97bf3b`.
Commits enviados ao remoto (até e865fcd e o registro da troca Bio).

**Base em produção:**

| Produto | Estado | sha256 | Backup anterior |
|---|---|---|---|
| Hematologia | entrega 49, desde 27/11 05:18 | `b8c501144f1c8e0f…` (41.003.831 bytes) | `_backup_pre_integracao_2026-11-27_0518` |
| Bioquímica | entrega 49, desde 27/11 11:45 (gate refeito `_entrega_2026-11-27_0918`, 26/26) | `0e600d2fd263a855…` (36.699.090 bytes) | `_backup_pre_integracao_2026-11-27_1145` |

### Critérios do gate (entrega 49)

| Critério | Estado | Evidência |
|---|---|---|
| Validação integrada | ✅ PASS | 2ª tentativa (eb13620), `--direcionada` + 10 `--com`: 26/26 por produto. Bio `_entrega_2026-11-26_2333`; Hema `_entrega_2026-11-27_0157` (G03 do qa_graficos = ambiente, passou na retomada 8/0; qa_etl 63/0 no rerun isolado após a5a263b). Logs não versionados |
| O gate barra a regressão | ✅ | 1ª tentativa (c8137a3) barrada no qa_final T17 nos dois; produção não trocada. Causa: premissa do teste × estado da produção (repetições reais na Bio; Hema no lote 625311 com Ano 2025). Correção só do teste (eb13620); rerun 29/0 nos dois |
| Funções essenciais | ✅ | qa_final, qa_lotes_auto, qa_westgard_sequencia, qa_troca_lote, qa_blocos_lote, qa_fluxo_manual, qa_alvos_manual OK nos dois |
| Cálculos = oráculo | ✅ | Tester: Sigma = oráculo em 22 fronteiras; Estatística M e Painel J = oráculo em todas as linhas (Bio 58/57, Hema 31/28). Fórmula do Sigma, motor e Westgard/LJ inalterados |
| Recebimento/ATUALIZAR/integração | ✅ (em cópia) | qa_sync OK, qa_etl Bio 64/0 e Hema 63/0, qa_migracao_adr070 2/0 |
| Segurança/blindagem | ✅ | qa_seguranca 20/0; qa_adr084 17/0; qa_usuarios_adr084 12/0; blindagem TRAVADO nos dois |
| Validação independente | ✅ VALIDADA | Tester `repro_e49_adr103.py`: Bio 24/0, Hema 23/0, itens 1–5; Y00 sha inalterado |
| 0 P0 e 0 P1 | ✅ | relatório 49, §5 |
| Proteção/recuperação | ✅ | backups acima; Bio intacta (sha = backup); sha no MANIFESTO |
| Documentação | ✅ | ADR-103, MANIFESTO (Hema), BACKLOG, relatório 49 |

### Pendências

- **P0:** nenhuma. **P1:** nenhuma.
- **Troca da Bio:** feita em 27/11 11:45. A 1ª tentativa (WinError 32, arquivo aberto) e a espera recusaram porque o laboratório gravou a produção às 09:16; gate Bio refeito sobre a produção atual, 26/26, troca com backup e sha (MANIFESTO).
- ~~Achado para decisão do usuário (27/11): regra sugerida × classe em σ = 4,00 e 5,00~~ decidido em 02/12: opção A (ADR-104 §1).
- ~~Tarefa 5 "INADEQUADO"~~ decidida em 02/12: "Insatisfatório" (ADR-104 §2).
- **Verificação visual (não é defeito conhecido):** Painel compacto (topo, J6:J9, H4:I4) e tabela N114 com o botão, nos
  dois produtos. Política sem captura de tela; qa_adr103 e o Tester provam a estrutura.
- **Para o usuário/RT (configuração, não defeito):** a produção Hema está no lote 625311 com Estatística Ano De/Até
  2025; o lote não tem dados nesse ano, então a tela de Estatística da Hema aparece vazia até ajustar Ano De/Até para 2026.
- **Para o RT (herdado da 48):** conferir os alvos de Cálcio N1, LDH, Magnésio N1, Cloro, Lipase (Bio) e RDW-SD N2 (Hema).
- **P2 (herdadas, sem mudança):** OC-0067/BK-05 (senha das abas no repositório); 4 E01 de governança na Bio; OC-0011,
  OC-0039, logins do cadastro central, Ano EP N4; trava `~$` da Bio (ambiente).
- **P3 (backlog):** entrega 49: BK-26 (BI), BK-27 (cores Analitos), BK-28 (lint), BK-29 (largura N114 Hema), BK-30
  (qa_fluxo_ceq Hema), BK-31 (V07 do Tester). Anteriores: BK-23 a BK-25 e demais.
- **Fora da release técnica:** a aprovação do RT e da qualidade, uma etapa humana documentada.

### O que resta da 49

**(Usuário)** Ajustar Ano De/Até da Estatística da Hema para 2026; conferir visualmente o Painel compacto e a N114.
A troca da Bio, o MANIFESTO, o push e a definição da Tarefa 5 estão resolvidos.

## Histórico: entrega 48 (RC aprovado em 25/11/2026; Hema substituída pela 49 em 27/11, Bio até a troca)

**Fase:** a ETAPA 7 está concluída. O relatório é
`_arquitetura/agentes/relatorios/2026-11-25_RELEASE_entrega48.md`. Veredito: **QC_INI — RELEASE CANDIDATE APROVADO
PARA ENTREGA** (release técnica do código).

A entrega 48 é o ADR-102: alvos do laboratório por lote e período; transferência Média/DP; exceção temporária;
vigilância bula/Unity no Painel, da linha 97 em diante. É uma mudança de escopo autorizada pelo dono em 25/11. Ela está
em produção desde 25/11, no commit `58d2847`. A implementação está no `8e38d99`, e a correção do gate no `58d2847`.

**Os dois commits ainda não foram enviados ao remoto.** O push vem com o diff conferido.

**Base em produção (sha da troca, antes do 1º ATUALIZAR):**

| Produto | sha256 | Bytes | Backup anterior |
|---|---|---|---|
| Bioquímica | `0eca3fac6734fc7a…` | 36.525.733 | `_backup_pre_integracao_2026-11-25_2009` |
| Hematologia | `846b2bf4b0b3b06c…` | 41.073.728 | `_backup_pre_integracao_2026-11-25_2222` |

O sha completo está no MANIFESTO.

### Critérios do gate (entrega 48)

| Critério | Estado | Evidência |
|---|---|---|
| Validação integrada | ✅ PASS | `entregar.py --direcionada --com qa_desempenho,qa_usuarios_adr084,qa_adr095`: 18/18 suítes por produto, 36 OK, 0 FAIL. Logs em `_entrega_2026-11-25_1806/` (não versionado) |
| O gate barra a regressão | ✅ | a 1ª tentativa (8e38d99) foi barrada pelo qa_adr090 V02 nos dois produtos, e a produção não foi trocada. A causa foi medida e corrigida só na posição dos botões (ADR-102, "Correção do gate"). Em cópia: qa_adr090 Bio 21/0, Hema 23/0 |
| Funções essenciais | ✅ | qa_final 29/0, qa_lotes_auto 14/0, qa_westgard_sequencia 29/0, qa_troca_lote 3/0, qa_blocos_lote 14/0, nos dois produtos |
| Cálculos = oráculo | ✅ | qa_alvos_manual 35/0 nos dois (oráculo `calcular_alvos` em Python); Tester X01/X05a = oráculo; X05b (LJ) e X05c (Westgard 1-3s) usam o alvo gravado. O motor e as regras estatísticas não mudaram |
| Recebimento/ATUALIZAR/integração | ✅ (em cópia) | qa_sync OK (S4, S5, S6), qa_etl Bio 64/0 e Hema 63/0, qa_migracao_adr070 2/0. **O ATUALIZAR na produção depois da 48 ainda não foi conferido** (a tarefa agendada roda sozinha) |
| Segurança/blindagem | ✅ | qa_seguranca 20/0; qa_usuarios_adr084 12/0; blindagem TRAVADO (42 abas, só a Login visível) |
| Validação independente | ✅ VALIDADA | Tester: fase 1 com ressalvas baixas (D-01 a D-03 → BK-23); fase 2 `repro_e48_alvos.py` Bio 14/14 e Hema 14/14, com o sha da produção inalterado (Y00) |
| 0 P0 e 0 P1 | ✅ | relatório 48, §5 |
| Proteção/recuperação | ✅ | backups acima; sha no MANIFESTO |
| Documentação | ✅ | ADR-102 (adendo, revisão e correção do gate), GUIA_DE_USO 4c, MANIFESTO, BACKLOG, relatório 48 |

**Limitação de dados:** na Hema, a faixa IDEAL (≥ 90) não foi exercitada com dado real. O maior N1 do lote de teste é
83, por isso a cópia usou `ALVO_N_IDEAL = 78`. Na produção, o valor instalado é 90 (BK-24).

### Pendências

- **P0:** nenhuma. **P1:** nenhuma.
- **Verificação pendente (não é defeito conhecido):** a verificação visual da seção do Painel, da linha 97 em diante, e
  dos botões. A política proíbe captura de tela; o qa_adr090 V02 prova a posição.
- ~~1º ATUALIZAR depois da 48~~ feito em 26/11 nos dois produtos (Bio +191, Hema +124; sem erro novo de QA: Bio 4 E01
  já conhecidos, Hema 0), junto com a **ação pontual** pedida pelo usuário: inativar só em nov/2026 os resultados com
  1-3s que foram repetidos no mesmo dia dentro de ±3DP (Bio 13, Hema 31; MANIFESTO 26/11). Não é regra nova do sistema.
  Escopo escolhido pelo usuário: nov/2026. A simulação do histórico inteiro (out/2025 em diante) deu 783 na Bio e 275 na Hema,
  e nada disso foi aplicado.
- **Para o RT (dado/alvo, não defeito de código):** em nov/2026 há violações persistentes **sem repetição**, compatíveis
  com alvo que não corresponde ao lote: Cálcio N1 z≈−15 diário; LDH e Magnésio N1 z≈+30 em 06/11; Cloro e Lipase
  rondando −3 a −4; na Hema RDW-SD N2 +4 a +15 quase diário. Conferir os alvos desses analitos no Painel (ADR-102).
- **P2:**
  - OC-0067/BK-05: a senha das abas está no repositório público, inclusive em `testes/qa_final.py:64`. A aceitação do
    risco ainda não foi registrada.
  - 4 E01 de governança na Bio: inativações sem MOTIVO.
  - OC-0011, OC-0039, logins do cadastro central, Ano EP N4.
  - Trava `~$` da Bio (ambiente).
- **P3 (backlog):**
  - entrega 48: BK-23 (D-01 a D-03), BK-24 (L11 a L15), BK-25 (spinner);
  - anteriores: BK-20, BK-21; BK-19 (Alta) e BK-22 (Média), sem efeito enquanto a gravação em massa do ADR-100
    estiver aposentada (ADR-102); BK-10 superado pelo ADR-102 §1.
- **Fora da release técnica:** a aprovação do RT e da qualidade, uma etapa humana documentada.

### Próxima ação objetiva

1. **(Usuário)** Conferir visualmente a seção do Painel da linha 97 em diante, nos dois produtos. Pontos a ver:
   - os botões não cobrem texto ("Aplicar Alvos ao Lote", "Liberar digitação manual", "Gravar valores manuais",
     "Registrar parecer");
   - a exceção aparece TRANCADA;
   - a grade bula/Unity está legível.
2. ~~Push~~ feito em 25/11 (`be185df`, com `8e38d99` e `58d2847`), diff conferido: sem senha, caminho de rede, `.xlsm` ou dados.
3. ~~1º ATUALIZAR depois da 48~~ feito em 26/11 (ver Pendências). **RT:** conferir os alvos de Cálcio N1, LDH, Magnésio N1, Cloro, Lipase (Bio) e RDW-SD N2 (Hema).
4. **ADR-100 em massa aposentado:** não aplicar o `aplicar_alvos_ciq.py` sem `--simular` em produção. O alvo passa a ser
   definido pelo analista no Painel (ADR-102). A pendência "RT revisar o CSV" da entrega 47 fica sem efeito, salvo uma
   decisão nova do usuário.
5. Depois: BK-05 (senha das abas) como a próxima entrega própria.

## Histórico: entrega 47 (RC aprovado em 25/11/2026, substituída pela 48)

- **Relatório:** `_arquitetura/agentes/relatorios/2026-11-25_RELEASE_entrega47.md`.
- **Código:** commit `c362922`.
- **Gate:** 21/21 suítes por produto, blindagem TRAVADO.
- **Tester 47:** VALIDADA (A-01, instalar_adr101, ferramenta ADR-100 em cópia).
- **Produção 47 (depois do ATUALIZAR de 24/11):** Bio `27526469…`, Hema `53fe8cc8…`.
- **Conteúdo:**
  - ADR-099 (Material e avisos do CEQ);
  - ADR-101 (Sigma em 6 faixas, piso 0);
  - P1 da Liberação (a assinatura acompanha o RUN) corrigido na 46;
  - A-01 (troca de lote sem login não apaga as assinaturas) corrigido na 47.
- **Equivalência VBA × PQ (gate 47, `--fixtures`):** Bio 37.009 e Hema 49.266 linhas, 0 divergências.
- **O-1 (gravação):** `ExecuteMso("FileSave")` grava; `wb.Save()` pela COM com eventos ligados não grava. Fica P3
  (BK-21).
- **Limitações registradas na 47, ainda válidas:**
  - F04 do qa_fluxo_manual NAO_EXECUTADO, por falta do caso nos dados (BK-20);
  - na Bio, o ADR-101 só exercita 4 das 6 faixas.

## Testes que não fecharam em casa (ambiente, não defeito do produto)

- O Excel 16.0.20625 de casa cai ou trava (0xc0000005, "Membro não encontrado", timeout). Nesses casos, rodar a suíte
  sozinha de novo.
- Dados antigos de cópias de 05/10 afetam o qa_adr088 R12c, o qa_blocos_lote BN/B00 e o qa_corrida_lote (BK-15).
