# QC_RELEASE_STATUS — QC_INI

Documento de acompanhamento do fechamento de versão. **Ler no início de toda sessão; atualizar no fim.** Mantido pelo
`qc-release-manager` (`.claude/agents/qc-release-manager.md`, procedimento `/qc-release`).

> **11–12/12/2026 — ADR-113, 114 e 115 EM PRODUÇÃO nos dois (pedidos do usuário):**
> - **ADR-113+114:** Bio `8bf2e6a2…` em 11/12 15:18 (backup `_backup_pre_integracao_2026-12-11_1518`); Hema `2acb7f8a…` em 11/12 16:42 por `trocar_producao.py` (29 suítes OK; backup `_backup_pre_integracao_2026-12-11_1642`).
> - **ADR-115** (Média/DP fica no Painel; Violação amarelo/preto; materiais Bio SORO/URINA/SANGUE/FLUIDO BIOLÓGICO e Hema +FLUIDO BIOLÓGICO; Bio Painel colunas A/N): Hema `77921dc6…` em 12/12 00:16 (backup `_backup_pre_integracao_2026-12-12_0016`); Bio `53733aeb…` em 12/12 00:18 por `trocar_producao.py` (25 suítes OK; backup `_backup_pre_integracao_2026-12-12_0018`). Código `a6ee0ff`.
> - **Testes corrigidos (dependiam da data/dados, produto inalterado):** qa_etl E11f e qa_inativar_ux (lote do Painel 630911 recém-aberto, n<20); qa_adr114 V01. Reexecuções isoladas por ambiente: qa_graficos G03 (zoom 130%), qa_adr105 T14 (1,02 s vs 1 s), qa_etl E15 (dados novos do DB_SEAC no meio do teste).
> - **Falta (usuário):** senhas dos profissionais no central (LIBERAR → REDEFINIR SENHA → BLOQUEAR → ATUALIZAR PROFISSIONAIS); conferir na tela o "fica no Painel" (inativar e Média/DP).

> **10/12/2026 (noite) — ADR-113 (pedido do usuário), commit `05056f3`:**
> - **O que muda:** a aba Usuarios vira "Profissionais Registrados", uma cópia do `tb_registro_usuários` do central (Power Query + imagens), atualizada pelo botão ATUALIZAR PROFISSIONAIS. A Liberação passa a ser por corrida: INICIADO (técnico) e FINALIZADO (analista/ADM), com nome completo, data e hora e assinatura, por duplo clique com login e senha. No central: LIBERAR do ADM, REDEFINIR SENHA sem a senha antiga, abas protegidas e coluna ASSINATURA livre.
> - **Central em produção:** `7681147fd5bdb30e` às 18:12 (backup `_backup_pre_adr113b_2026-12-10_1812`; antes: `7915f1dd`, backup `_backup_pre_adr113_2026-12-10_1436`).
> - **Testes em cópia:** qa_adr113 8/0 (Hema e Bio); qa_cadastro_adr113 10/0. Na Bio: qa_seguranca, liberacao_run, inativar_ux, lotes_auto, adr084, adr085, adr089, adr090, adr107 e fluxo_manual OK. O qa_adr087 V02 (botão adr102_liberar sobre um texto do Painel) já falhava em 03/12, com evidência idêntica: não é regressão.
> - **Revisão adversarial:** 4 achados confirmados e corrigidos: aba salva sem proteção pelo Ctrl+B; somente leitura; reinstalação do central; caminho absoluto na entrega. P3 no BK-49.
> - **Em andamento:** `entregar.py Hematologia Bioquimica --direcionada` (28 suítes, log em `%TEMP%\qcw\entrega113.log`).
> - **Falta (usuário):** nenhum profissional tem senha no central. O ADMIN faz o primeiro acesso em LIBERAR (senha + confirmar), e cada um cria a sua em REDEFINIR SENHA. Depois, ATUALIZAR PROFISSIONAIS nos QCs (há o botão na tela de login).

> **10/12/2026 (tarde) — ADR-112, nos DOIS produtos:**
> - **O que corrige:** um lote novo já ganhava o bloco completo na aba Analitos, mas os botões de abrir/recolher dos blocos novos ficavam presos nas linhas ocultas do bloco de cima, e o clique podia abrir o bloco errado. Agora os botões ficam sempre no cabeçalho do próprio lote e o clique identifica o bloco pelo nome do botão.
> - **Produção:** Hema `ae3ff38f0c11121a…` (backup `_backup_pre_integracao_2026-12-10_1247`) e Bio `3e61d9712b24866e…` (backup `_backup_pre_integracao_2026-12-10_1254`). A Bio passa a ter também os ADR-109, 110 e 111.
> - **Regressão:**
>   - Hema: qa_adr112 7/0, qa_blocos_lote 14/0, qa_linhas_alvo 10/0, qa_lotes_limites 8/0, qa_adr111 11/0;
>   - Bio: qa_adr112 7/0, qa_blocos_lote 14/0, qa_lotes_limites 8/0, qa_adr111 11/0, qa_alvos_manual 35/0, qa_adr103 21/0, qa_linhas_alvo 10/0.
> - **Decisões do usuário (10/12):**
>   - (3) a conferência/aprovação de alvos pelo RT deixa de ser obrigação: o RT se concentra em liberar, autorizar e assinar as corridas analíticas do dia;
>   - (5) BK-47: não mexer, é irrelevante;
>   - simplificar as cores dos blocos vai para o BK-48 (P3).

> **10/12/2026:** três hotfixes na **Hematologia**, pedidos pelo usuário para o lote 630911 (sem alvos). Bio com o mesmo código no próximo gate (`qa_adr111` entrou nas SUITES_DO_LOTE).
> - **ADR-109:** o INSERIR TODOS cria a linha do lote cadastrado na LotesStore.
> - **ADR-110:** "só a Média" num lote sem DP avisava nada. Sem DP, o Painel fica SEM MÉDIA/DP, sem limites e sem Westgard; agora a macro avisa.
> - **ADR-111:** "só a Média" pergunta: manter o DP, usar o DP do LOTE ANTERIOR (o cadastrado imediatamente antes; um DP de TESTE é avisado e continua TESTE) ou usar o DP do período.
> - **Produção Hema:** `d40d4fa283b01b43…` desde 11:46, backup `_backup_pre_integracao_2026-12-10_1146`.
> - **Regressão:** qa_adr111 11/0, qa_alvos_manual 35/0, qa_adr103 21/0, qa_linhas_alvo 10/0. Revisão independente (VBA + CQ) com os achados corrigidos.
> - **Achado de dados:** na Hema, os lotes 528211 a 625311 só têm Média/DP de TESTE (ADR-076, 1,5×). O único DP real anterior é o do 522611.
> - **Falta (usuário):** refazer o INSERIR TODOS no 630911.

> **09/12/2026:** a **entrega 54 (ADR-108)** está **em produção nos dois desde 09/12 20:43** (Bio `77cb826b616051a7…`, Hema `bffdc5c5c787e031…`; backups `_backup_pre_integracao_2026-12-09_2043`; código `89ce08d` + correção da trava de sha). Conteúdo: senha das abas fora do repositório (`senha_abas.py` + `.senha_abas.secrets`, rechaveada), mapa do CEQ sincronizado com os analitos (CAP e Controllab), aviso no Painel (M3) quando o provedor escolhido não tem resultados. Gate: 34 suítes direcionadas OK nos dois; troca feita por `trocar_producao.py` porque a trava da cópia original não previa a rechaveação (defeito da ferramenta, corrigido). Usuários da central chegam aos dois (8/8, papéis corretos); **SENHA_HASH vazio na central: o ADMIN precisa definir as senhas em CADASTRAR / REDEFINIR SENHA**. Falta (usuário): tornar o repositório privado. BK-46 resolvido pelo ADR-108; BK-47 novo (P3).

> **04/12/2026:** a entrega 53 (T52-1, sobre a 51 e a 52) está **em produção nos dois desde 04/12** (Bio `9c0f1548…`, Hema `12c1b068…`; código `e6cab29`). Relatório de release: `_arquitetura/agentes/relatorios/2026-12-04_RELEASE_entregas51_53.md`, **RC APROVADO PARA ENTREGA com ressalvas**. ATUALIZAR DADOS feito às 20:30 (Bio `a72a6143…`, Hema `c117cfe1…`). Falta: o ADM preencher o mapa do Controllab (T52-2); senhas das abas e repositório privado (usuário, na conclusão).

## Release: entrega 50 (ADR-104) — em produção nos dois produtos desde 03/12/2026, RC aprovado com ressalvas

**Fase:** ETAPA 7 concluída em 03/12/2026. Relatório: `_arquitetura/agentes/relatorios/2026-12-03_RELEASE_entrega50.md`.
Veredito: **QC_INI — RELEASE CANDIDATE APROVADO PARA ENTREGA**, release técnica do código, com ressalvas (T50-1 e T50-2).
Produto no commit `d01bc76`. Validação independente: `2026-12-03_TESTER_entrega50.md`.

**Base em produção (sha conferido em 03/12 às 10:46):**

| Produto | Estado | sha256 | Backup anterior |
|---|---|---|---|
| Hematologia | entrega 50, desde 03/12 08:54 | `adb085090ae6dc0c…` (41.017.207 bytes) | `_backup_pre_integracao_2026-12-03_0854` |
| Bioquímica | entrega 50, desde 03/12 09:07 | `140f4e0754ef7341…` (36.715.364 bytes) | `_backup_pre_integracao_2026-12-03_0907` |
| Imunologia | ADR-104 §2 (só rótulo), desde 02/12 10:48; **não mexer mais** | `6bce246b711bd53a…` (1.655.134 bytes) | `_backup_pre_integracao_2026-12-02_1048` |

### Critérios do gate (entrega 50)

| Critério | Estado | Evidência |
|---|---|---|
| Suítes direcionadas | PASS | 23/23 por produto, em etapas (parada no `adr101` em 02/12, queda do PC, retomadas); logs em `_entrega_2026-12-02_1049` |
| Cálculos e plano de CQ | VALIDADA | Tester, itens 1, 2 e 5, nos dois produtos |
| "Sem especificação do CLIA ou VB" | **NAO_VALIDADA em parte** | item 3: só o topo do Painel falha (T50-2) |
| Reinstalação com a opção salva | **NAO_VALIDADA** | item 4: para no 078 (T50-1); o 068 (D-50-1) passou |
| Desempenho da Bio | PASS, com ressalva | falhou 2 vezes e passou na 3ª; A/B: 50 dentro dos tetos 3/3 (medianas 235, 282, 225 ms), 49 em 2/3. Classificado como ambiente; teto 300 ms mantido |
| ATUALIZAR na produção com a 50 | **não observado** | em cópia, qa_sync e qa_etl OK; o sha da produção ainda era o da troca |
| Proteção e recuperação | PASS | blindagem TRAVADO; sha dos backups conferido |

### Pendências da entrega 50

- **P0:** nenhuma conhecida. **P1:** nenhuma conhecida.
- **T50-1 (P2, automação), entra na 51:** a fumaça do `instalar_adr078.py` lia J (Classe Sigma) em vez do status em AB e para
  quando o Painel está em analito sem ETp. Nada é salvo. Corrigido no código (linha 485), **não validado no Excel**.
- **T50-2 (P2, tela), entra na 51:** depois de mudar a ESPQ FONTE, o topo do Painel fica com o ETp antigo ou, na volta, com
  Sigma "-" e nenhuma regra iluminada. A Estatística está certa. Corrigido no código (`mEstatistica.EspecificacaoMudou`,
  `Especificacoes.cls`), **não validado no Excel**. **Contorno até a 51: ATUALIZAR DADOS depois de mudar a fonte.**
- **T50-3 (P3, teórico):** BK-36.
- **D-50-1:** resolvida no 068 (`af0ec96`; provada pelo Tester). O que resta da reinstalação é o T50-1.
- **D-50-2:** resolvida (GUIA com a opção nova e as 5 faixas).
- **D-50-3:** `.xlsm` e CSV com dados do laboratório fora do índice do git (`43b1b11`). O histórico ainda os contém: tratar
  com o repositório privado e as senhas, na conclusão do projeto.
- Seguem valendo as pendências da seção da entrega 49, menos o Ano da Estatística da Hema, que a 51 trata.

### Decisões do usuário que continuam valendo (02 e 03/12)

- Plano de CQ em σ = 4,00 e 5,00: opção A. "Insatisfatório" em todas as exibições do Sigma. Analitos: 3 cores (BK-27).
- **ETp e especificações são responsabilidade dos profissionais** (CLIA, depois VB; sem nenhuma, "Sem especificação"). O
  sistema não corrige ETp. A tabela de divergências do ADR-104 §5 fica para a conferência deles; não é pendência do sistema.
- Analito sem especificação: as regras de controle são definidas internamente pelo serviço.
- Imunologia encerrada; escopo só Hematologia e Bioquímica.
- **Senhas e repositório (OC-0067/BK-05): só na conclusão do projeto.** Não tratar antes nem perguntar de novo.
- A Estatística reflete o Painel e o filtro vale nas duas abas (ADR-105). Escolher só o Ano = "Ano inteiro".

### Entrega 51 (ADR-105, ADR-106, T50-1, T50-2 e datas de linha nova): EM PRODUÇÃO nos dois desde 04/12/2026

**Gate (03/12 à noite → 04/12, cópia limpa de `618651b`, `--direcionada` + 12 `--com`, MODO_FONTE=SEAC):** 30/30 suítes OK
por produto, 0 FAIL (qa_fluxo_ceq com 1 ALERTA, como antes). Produção trocada e sha conferido:
Bio `74952adfca14edb3…` (36.807.539 bytes, backup `_backup_pre_integracao_2026-12-03_2218`),
Hema `b5f1ca69a5144d3c…` (41.055.891 bytes, backup `_backup_pre_integracao_2026-12-04_0050`). Tester VALIDAR (04/12): VALIDADA nos dois; relatório: `2026-12-04_RELEASE_entregas51_53.md`. Faltava
(então) ATUALIZAR DADOS na produção (a cópia tinha dados até 25/11) pelo laboratório ou por
`aplicar_atualizar.py`.

Inclui o filtro único Painel = Estatística, as datas obrigatórias para gravar alvos e os segundos nas data-hora. Requisitos:
`2026-12-03_REQUISITOS.md` (o que não entrou: BK-35). O RC da 50 **não** cobre a 51.

**Em cópia (03/12):** qa_adr105 14/0, qa_adr104 13/0, qa_desempenho 5/0, qa_alvos_manual 35/0 e qa_sync, qa_fluxo_ceq,
qa_adr085, 088, 090, 094 e 095 OK nos dois produtos. Na cadeia completa de instaladores (`entregar.py --sem-testes`):
qa_adr086 11/0 (o Y06 do teste parcial era da cadeia incompleta). qa_adr087 R02 (registro novo da aba Registros aparecia
12/3/2026: o mesmo defeito do F02, já na produção 50) corrigido em `mCalibracao.AcrescentarLinha`: 14/0 na Hema e R02 OK
na Bio. O V02 da Bio (botão adr102_liberar 4 pt sobre o texto, desde a 48) foi para o BK-38. **Gate e troca: 04/12/2026**, a pedido do usuário.

**Reinstalação com a opção salva (item 4 da 50, T50-1), 03/12:** cópia de `d6060cf` com um analito em "Sem especificação"
(WBC na Hema, Proteína total na Bio) e os 38 instaladores do `entregar.py` por cima. **PASS em todos os passos nos dois
produtos**: a opção fica mantida e as outras fontes iguais. O estado final é igual ao da cópia de referência (Estatística,
plano, Painel, Especificações, Analitos e regras iluminadas), e o analito fica sem ETp e com as regras do serviço. A única
diferença é a hora de apuração no texto de A103 do Painel da Hema. Cobre o BK-33 e fecha o item 4 da 50.

**Achado na produção 50 (F02, P2, só apresentação):** a coluna DATA de `tblCQ_Final` e `tblDB_Recebimento` guarda m/d/yyyy
para linha nova; as linhas novas do ATUALIZAR podem mostrar mês/dia (DATA_HORA certa). Já tinha acontecido em 11/11. A 51
corrige no instalador 094 (`linha_nova`) e no `mEtlSync.Publicar`.

### Entrega 53 (T52-1), EM PRODUÇÃO nos dois desde 04/12/2026

**Defeito (Tester 04/12, P2):** o `ListRows.Add` da digitação direta e da janela deslocava as faixas acumuladas R2C:RC das
colunas de apoio S..X do CEQ; a rodada nova ficava sem `ordem_rodada` e sumia do Resumo, e a numeração de desvios podia
pular. Viés, ET, Sigma e incerteza não usam essas colunas. Correção: `mCEQForm.RepararFormulasCEQ` depois de cada linha
nova; reparo no `instalar_adr107.py` (15 fórmulas por produto na produção 52: 5 CAP + 10 Controllab); caso D08 no
qa_adr107. Nenhuma fórmula estatística mudou.

**Em cópia da produção 52 (antes do gate):** qa_adr107 Hema 10/0, Bio 9/0; qa_fluxo_ceq 13/0, qa_rodadas_cv 12/0 e
qa_adr089 10/0 nos dois. Reinstalar o 107 dá 0 mudança.

**Gate 53 (04/12, cópia limpa por `git archive` de `e6cab29`, `--modo SEAC --direcionada` + 15 `--com`):** 37 instaladores
OK e blindagem TRAVADO (42 abas, só Login) nos dois; 32/32 suítes por produto, 0 FAIL (qa_fluxo_ceq com 1 ALERTA,
OC-0069). Produção trocada e sha conferido às 20:25: Bio `9c0f1548f2393ab4…` (36.849.937 bytes, backup
`_backup_pre_integracao_2026-12-04_1728`), Hema `12c1b068caf64d64…` (41.115.782 bytes, backup
`_backup_pre_integracao_2026-12-04_2025`). Registro no `MANIFESTO_PRODUCAO.md`.

**Tester VALIDAR (04/12, sobre a produção 52):** 51 VALIDADA nos dois; 52 VALIDADA COM RESSALVAS (T52-1, corrigido na 53;
T52-2, configuração). Regressão: Bio 135/1 (BK-38), Hema 137/0. A 53 não teve Tester independente (só suítes, D08 e gate).

**Pendências (nenhum P0/P1):** T52-2 (P2, configuração): o ADM preenche os nomes do Controllab no mapa W:Y da `EQA_Base`
antes de usar esse provedor (GUIA §5; aviso = BK-46). BK-38 (V02 da Bio, visual). BK-37 (BI, critério estatístico,
aguarda autorização). ATUALIZAR DADOS na produção feito em 04/12 às 20:28–20:30 por `aplicar_atualizar.py` (Bio +1.113 ATIVO, sha `a72a6143…`; Hema +961 ATIVO, sha `c117cfe1…`; blindagem TRAVADO; ver MANIFESTO). Senhas/repositório privado: usuário, na conclusão.
Aprovação do RT e da qualidade: etapa humana.

### Entrega 52 (ADR-107), EM PRODUÇÃO nos dois desde 04/12/2026: CEQ digitado pelo técnico, data, CAP x Controllab pelo Painel

Pedido do usuário em 03/12/2026 (exceção de escopo do dono do produto). Parecer do release manager no mesmo dia:

| ID | Item | Prior. |
|---|---|---|
| C52-1 | Células do CEQ travadas para TÉCNICO e ANALISTA (só o ADM digita; a janela "Registrar resultado do CEQ" aceita todos) | P2 (P1 se a janela também falhou) |
| C52-2 | Teto de 5.000 linhas na `EQA_Base`; a consolidação para em silêncio (`mEQA.bas:447`) | P1 latente: medir o volume |
| C52-3 | Data de cada resultado de CEQ: não existe | P3, exceção de escopo |
| C52-4 | CAP e Controllab em abas separadas | já atendido |
| C52-5 | Escolha do provedor pelo Painel: a Bio já tem (M4, por analito); a Hema só na Estatística R4 (global) | P3, exceção de escopo |
| C52-6 | Teste de ponta a ponta com o Controllab (o qa_fluxo_ceq usa só o CAP) | P2 |
| C52-7 | BI: `BiasEQ(an2, anoBI, "SIGNED")` sem provedor/rodada pode juntar CAP e Controllab (BK-37) | P2 até medir; critério estatístico: autorização |

**Decisões do usuário (03/12/2026, à noite):**

1. O que falhou foi digitar nas células ("as células estavam trancadas"); a janela não foi usada. C52-1 fica P2.
2. Digitam na célula: **técnico, analista e ADM**. Fórmulas e colunas calculadas continuam bloqueadas.
3. "Sem limites" = **sem limite de linhas** (C52-2). Os limites de aceitação do provedor não mudam.
4. Data: **obrigatória, e os resultados antigos serão preenchidos** pelo laboratório. Até lá, a linha sem data avisa. A
   data não entra no cálculo do viés.
5. Provedor de referência na Hema: **por analito, pelo Painel, como na Bio**.
6. BI (C52-7): **não corrigir**; fica no BK-37.

Nada disso entra na 51.

**Resultado em cópia (04/12/2026, código `fb991a0`, cópias da produção 51):**

- qa_adr107: Hema 9/0, Bio 8/0. qa_rodadas_cv 12/0 nos dois (R00: 0 diferença contra a produção 51). qa_fluxo_ceq 13/0
  nos dois. qa_adr090 (Hema) 23/0. qa_adr087: Hema 14/0; Bio 13/1 (V02 = botão `adr102_liberar`, BK-38, anterior à 52).
- Regressão depois da revisão: qa_desempenho, qa_incerteza, qa_adr089, qa_adr085, qa_seguranca, qa_adr105 e qa_adr092
  passaram nos dois (7/7 por produto, 0 FAIL).
- Cadeia inteira dos instaladores (`--sem-testes`, cópia limpa do `fb991a0`): os dois instalados e blindados (TRAVADO),
  089/090/107 OK, produção não tocada. Reinstalar o 107 dá 0 mudança.
- Revisão independente: nenhum P0/P1; 5 correções na 52; BK-39 a BK-43 no backlog (ver ADR-107).

**Gate (04/12, OK do usuário):** Bio 32/32, trocada às 08:53. Hema: o 1º gate parou no qa_graficos G03 (o vigia de zoom não reagiu em ~1 s; ambiente: sozinha na mesma cópia deu 8/8); gate refeito só da Hema, 32/32, trocada às 13:18. Registro no `MANIFESTO_PRODUCAO.md`.

### Próxima ação objetiva

1. ~~ATUALIZAR DADOS na produção~~ feito em 04/12 às 20:28–20:30 por `aplicar_atualizar.py` (Bio +1.113 ATIVO, sha `a72a6143…`; Hema +961 ATIVO, sha `c117cfe1…`; blindagem TRAVADO; ver MANIFESTO). Antes era: ATUALIZAR DADOS na produção com a 53 (pelo laboratório ou por `aplicar_atualizar.py`, com backup e sha) e conferir
   o Sync_Log e o QA_INTEGRACAO.
2. **ADM:** preencher os nomes do Controllab no mapa W:Y da `EQA_Base` antes de usar esse provedor (T52-2).
3. **Usuário, na conclusão:** senhas das abas e repositório privado (OC-0067/BK-05).

## Histórico: entrega 49 — em produção de 27/11 a 03/12/2026 (substituída pela 50)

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

**Base da 49 (agora é o backup da 50):**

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
