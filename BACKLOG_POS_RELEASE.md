# BACKLOG PÓS-RELEASE — QC_INI

Melhorias que **não impedem a entrega**. Não são tarefas da release atual (feature freeze desde 23/11/2026). Quem
classifica e acrescenta: `qc-release-manager`. Prioridade futura: Alta / Média / Baixa. Risco: risco de implementar.

| ID | Melhoria | Componente | Justificativa | Benefício esperado | Prior. futura | Risco |
|---|---|---|---|---|---|---|
| BK-01 | Destacar o manual colado com analito/lote/equipamento fora do cadastro (A11 + realce) | ETL manual / QA (OC-0020) | Hoje fica ATIVO e não aparece no Painel; mitigado por orientação | evita omissão silenciosa de uma corrida | Alta | Baixo |
| BK-02 | Lote FORA_DO_CQ/SO_ANALITOS não pedir Média/DP ("SEM CORRIDA" explicado) | Painel/Analitos (OC-0070) | número certo; mensagem confunde | menos dúvida do usuário | Média | Baixo |
| BK-03 | Rótulos: "pior corrida do período" no status; "Últ. violação"/"Classificação" = lote inteiro | Painel (OC-0025, 0046) | interpretação | leitura correta da tela | Média | Baixo |
| BK-04 | Rotular o Sigma dos blocos da aba Analitos como "do cadastro" (não oficial) | Analitos (OC-0010) | 3 Sigmas na tela; o oficial é Estatística L = Painel I | evita confusão | Média | Baixo |
| BK-05 | Trocar a senha das abas (texto puro no repositório público) | Segurança (OC-0067) | barreira real é o login PBKDF2 + permissão da pasta | reduz exposição | Alta (até ~2 semanas) | Médio (entrega própria) |
| BK-06 | Aviso quando o provedor digitado no CEQ ≠ provedor do bias do analito | mCEQForm (OC-0069) | latente (mapa Controllab vazio) | evita "entra no bias" falso | Média | Baixo |
| BK-07 | Checagem de papel (SUPERVISOR/ADMIN) para editar a coluna Material | mMaterialLote / Configuração (ADR-099) | hoje vale a proteção da aba | governança | Média | Baixo |
| BK-08 | LÍQUOR e SANGUE na lista de material da Bio | de/para + ADR-099 | exige linhas novas no de/para (decisão do laboratório) | cobre outros controles | Baixa | Médio |
| BK-09 | Desempenho do Inativar (20–30 s) e do "aguarde N s" fixo | mIntegracao / UX (OC-0060, 0063) | usabilidade, sem efeito no resultado | rotina mais rápida | Média | Médio |
| BK-10 | **SUPERADO pelo ADR-102 §1 (25/11):** o botão "20 primeiros" fica como está; não passa a 40. ~~Botão CIQ (20 primeiros) passar a 40 como o ADR-100~~ | mLotes.PreencherVaziosCIQ | coerência com o alvo do laboratório | padronização | Baixa | Baixo |
| BK-11 | Exclusão de outliers (|z|>3) e DP ≥ 20 dias no alvo do laboratório | aplicar_alvos_ciq (ADR-100) | CLSI C24; hoje sem exclusão (revisão do RT pelo CSV) | alvo mais robusto | Média | Médio |
| BK-12 | Alvo por equipamento na Bio (DIMENSION 1 × 2) | LotesStore (ADR-073 limitação) | alvo único mascara viés entre aparelhos | CQ por aparelho | Média | Alto (estrutura) |
| BK-13 | Power BI: BiasEQ com o mesmo filtro de provedor/rodada da tela | mBI (Bio) | BI diverge da tela | coerência | Baixa | Baixo |
| BK-14 | `NumeroCEQ`: "1.234" sem vírgula lido como 1,234 | mCEQForm | CEQ ≥ 1000 com ponto de milhar | entrada robusta | Baixa | Baixo |
| BK-15 | Testes: R12c (qa_adr088), qa_corrida_lote e qa_blocos_lote BN escolherem dados que cumpram a pré-condição | testes/ | falham em cópia com dados antigos (ambiente) | gate menos sensível a dados | Baixa | Baixo |
| BK-16 | Teste automático do retrato na seleção (R10) | testes/qa_adr097 (OC-0087) | comportamento validado à mão | cobertura | Baixa | Baixo |
| BK-17 | Itens de rótulo/visual: I01 sem matriz (0022), "Outro" sem complemento (0026), H3 (0037, 0045), período ao voltar (0038), ponto cortado (0047), lote de urina sem gráfico (0061), GUIA "etapa k de 7" (0064), bloco por ano no Eng_Saida (0077) | Painel/QA/GUIA | todos com orientação (PRONTIDAO §2, classe B) | acabamento | Baixa | Baixo |
| BK-18 | Lentidão pela tarefa DB_SEAC a cada 2 min | automação do laboratório (OC-0065) | ambiente | rotina mais fluida | Baixa | Médio |
| BK-19 | Triagem do `--simular` (ADR-100): critério de DP inflado (DP novo > 2× bula), teste binomial no % fora de 3 DP, ≥ 20 dias (CLSI C24), régua D1×D2 pelo DP da bula | aplicar_alvos_ciq / revisão do RT | parecer CQ 24/11: os critérios (a)–(e) deixam passar o N1 dos lotes 8974/8977 | revisão do RT mais segura | Alta (sem efeito enquanto a gravação em massa do ADR-100 estiver aposentada pelo ADR-102; volta a ser pré-requisito se ela for reativada) | Baixo (só relatório) |
| BK-20 | F04 do qa_fluxo_manual (R_4s com manual) com dado sintético em vez de depender dos dados reais | testes/qa_fluxo_manual | NAO_EXECUTADO nos dois produtos em 24/11 (sem caso válido nos dados) | cobertura da regra | Média | Baixo |
| BK-21 | Teste S19b no qa_seguranca: gravar pelo comando da interface (ExecuteMso FileSave) e exigir mudança no disco; documentar que `wb.Save()` pela COM com eventos ligados não grava (Saved fica False) | testes/qa_seguranca, EstaPastaDeTrabalho (O-1 do Tester, 25/11) | medido 25/11 nos dois produtos: FileSave grava; COM+eventos não grava; ferramentas gravam com eventos desligados | S19 hoje não prova a gravação | Média | Baixo |
| BK-22 | aplicar_alvos_ciq: conferir o sha do backup e `makedirs(exist_ok=True)`; testar a gravação real na Bio (pares insuficientes, 2 níveis) e `--forcar` | ferramentas/aplicar_alvos_ciq.py (ADR-100) | Tester 25/11: tudo-ou-nada, trava e backup corretos; esses dois pontos são P3 | robustez | Média (sem efeito enquanto a gravação em massa do ADR-100 estiver aposentada pelo ADR-102) | Baixo |
| BK-23 | ADR-102 rastreabilidade da transferência parcial: N/período de AA:AO por campo (Média e DP separados); linha sem histórico não marcar o campo não transferido como PRÓPRIO; nível mantido não reescrever a origem W anterior | src/comum/mAlvosRef.bas (D-01..D-03 do Tester, 25/11) | Audit_Log guarda o histórico completo; só o resumo em AA:AO/W fica impreciso | auditoria mais fiel | Média | Baixo |
| BK-24 | qa_alvos_manual: casos A11 (DP = 0), M06 (bit TESTE nos modos 2 e 3), rebloqueio no Workbook_Open/BeforeClose (L13, hoje só conferido no código), sessão com login, `Quem()` pela sessão (L15); IDEAL com N1 ≥ 90 na Hematologia quando houver lote assim (L14). O E11 (troca de analito tranca a exceção) foi coberto pelo X07 do repro_e48 | testes/qa_alvos_manual.py | lacunas L11–L15 do Tester 25/11 (o repro_e48 cobre L1–L10) | cobertura | Média | Baixo |
| BK-25 | Painel: refazer a apuração (linhas 100–102) quando o analito muda pelo spinner | mAlvosRef / Painel.cls | hoje o Aplicar recalcula pelo analito atual (nada grava errado), só a tela fica defasada | clareza | Baixa | Baixo |
| BK-26 | BI: o modelo (`Fato_QC.tmdl`, SWITCH com os rótulos antigos) e os visuais com as 5 classes da regra institucional do Sigma (ADR-103) | PowerBI/ | a BI_Data já recebe os rótulos novos (mBI chama mQualidade.ClassificarSigma); o modelo não os reconhece. ADR-104: o analito "Sem especificação do CLIA ou VB" sai no BI com o plano vazio (SEM DADOS), não com todas as regras | coerência do BI com a planilha | Alta (quando o BI for retomado) | Baixo |
| BK-27 | Aba Analitos: cor do Sigma por bloco (`mLotesBlocos.CoresSigma`, 3 cores ≥ 6 / 3–6 / < 3) nas 5 faixas institucionais | src/comum/mLotesBlocos.bas | coerente nas fronteiras 3 e 6; só a cor é mais grossa. **Decisão do usuário em 02/12/2026 (ADR-104 §4): manter 3 cores; só reabrir a pedido dele** | padronização visual | Baixa | Baixo |
| BK-28 | lint_vba: acusar declaração de módulo (Const/Dim/Private) depois do primeiro procedimento | estudos/lint_vba.py | entrega 49: o erro só apareceu na compilação do Excel (30 s perdidos por instalação) | falha mais cedo | Média | Baixo |
| BK-29 | Hematologia: tabela de digitação da bula (N114:X154) passa da largura de encaixe do Painel (U) | ADR-103 §4 | é preciso rolar para a direita | visualização | Baixa | Baixo |
| BK-30 | qa_fluxo_ceq na Hematologia: pré-condição F01 sem caso (mapa do CAP + CV pooled em todos os níveis) — já falhava na produção da entrega 48 | testes/qa_fluxo_ceq.py | a Bio cobre o fluxo; a classe M da Hema é coberta pela qa_adr103 S03 | cobertura | Média | Baixo |
| BK-31 | qa_adr103: caso V07 (cópia A × B no modo 2 do "Aplicar a vários analitos" = botão de um analito, só Média) | testes/qa_adr103.py | proposta do Tester VALIDAR 27/11; o repro_e49 já provou AplicarAlvosVarios = AplicarAlvos isolado em duas cópias | cobertura do modo 2 no gate | Baixa | Baixo |
| BK-32 | qclab (Streamlit): "inaceitável" na legenda do Sigma < 3 → "insatisfatório" (a avaliação do CEQ "Inaceitável" não muda) | qclab/app.py:762 e 1050 | o ADR-104 §2 cobriu as planilhas de controle (.xlsm); o app está fora da cadeia de entrega | nomenclatura única | Baixa | Baixo |
| BK-33 | qa_adr104: caso I02 com um analito na opção "Sem especificação" e a cadeia inteira de instaladores por cima (a correção da fumaça do 068, D-50-1, é P2 e não fica no backlog) | testes/qa_adr104.py | o I01 só chama as funções, com a fonte original; o I02 escrito para a 51 cobre só a fumaça do 078 (T50-1), não a cadeia. Em 03/12 a cadeia completa passou em cópia, à mão (STATUS, entrega 51); falta o caso automático | reinstalação provada no gate | Média | Baixo |
| BK-34 | Filtro único (ADR-105): aviso de n < 20 por linha, botão "Voltar à rotina", desvincular as abas, comparar anos | ADR-105 Backlog | melhorias levantadas na avaliação; o pedido do usuário não depende delas | leitura e conveniência | Baixa | Médio |
| BK-35 | Lacunas P2 e P3 da revisão de requisitos de 03/12 que não entraram na 51 (aviso do manual fora do cadastro OC-0020, passo a passo de analito novo no GUIA, filtro por analito no CEQ, aviso no topo do Painel, entre outras) | relatorios/2026-12-03_REQUISITOS.md | pedidos do usuário ainda parciais | ver cada item | Média | Baixo a médio |
| BK-36 | T50-3: ruído de ponto flutuante em σ = 4 e 5 (de 1 a 4 ulp acima, o VBA passa à faixa de cima e a Cfg_PlanoQC B2 fica na de baixo, porque o Excel compara com 15 dígitos) | mQualidade / Cfg_PlanoQC (Tester 03/12) | teórico: em ±1e-6 está certo; o efeito é iluminar uma regra a mais. Mexe em critério de classificação: exige autorização do usuário, ADR e oráculo | mesma faixa em VBA e planilha também no limite numérico | Baixa | Médio |
| BK-37 | BI: bias do CEQ sem provedor e sem rodada (`mBI.bas:517`, BiasEQ "SIGNED") pode juntar CAP e Controllab e diverge do ABS da Estatística | src/{bio,hema}/mBI.bas | levantamento de 03/12 para a entrega 52 (C52-7); ligado ao BK-26 | BI coerente com a Estatística | Média | Médio (critério estatístico: autorização, ADR e oráculo) |
| BK-38 | Painel da Bio: o botão adr102_liberar fica ~4 pt acima da linha 111 e cobre a borda de baixo do texto da linha 110 (qa_adr087 V02); já na produção desde a entrega 48 | instalar_adr102.py (posição do botão) | achado em 03/12 na cadeia completa da 51; reproduzido na produção 50 | tela sem sobreposição | Baixa | Baixo |
| BK-39 | Digitação direta do CEQ (ADR-107) sem as conferências da janela: ano com 4 dígitos, avaliação, SD negativo, LimInf > LimSup e **chave repetida** (a 2ª linha da mesma chave fica fora do viés; só o contador "chaves repetidas" do carimbo Z2 mostra) | mCEQForm.DigitacaoDiretaCEQ / Z3 das abas | revisão independente de 04/12 (P2, confirmado); a digitação para todos é decisão do usuário (ADR-107 §2) e a janela continua sendo o caminho validado | aviso na aba (Z3) ao digitar chave repetida ou campo inválido | alta | baixo |
| BK-40 | Colar várias linhas novas de uma vez nas abas do CEQ: só a última linha vazia fica destravada e a aba é protegida, então o Excel recusa o bloco | mCEQForm.AcrescentarLinhaCEQ | revisão de 04/12 (P3); uma linha por vez funciona, mesmo desenho da aba Registros (ADR-087) | colar o arquivo do provedor direto na aba | média | médio |
| BK-41 | Hema: listas de Ano EP/Rodada (Estatística N4/P4) filtradas pelo R4 global; analito com o outro provedor não acha as próprias rodadas na lista (dá para digitar, é só aviso) | instalar_adr071.py (Hema, linhas 318-321) | revisão de 04/12 (P3); a Bio usa lstAnosCEQ/lstRodadasEQA | listas com os dois provedores, como na Bio | média | baixo |
| BK-42 | Ferramentas de auditoria da Hema (calc_independente, f2_ceq_hema, conferencia_cruzada_hema, segunda_opiniao_hema) usam o R4 para todos os analitos; depois do ADR-107 acusam divergência falsa no analito trocado no Painel M4 | _arquitetura/agentes/ferramentas | revisão de 04/12 (P3); não afeta o produto | oráculo com o provedor da coluna AR, como a qa_rodadas_cv | alta (antes do próximo ciclo de auditoria) | baixo |
| BK-43 | Bio: Delete no Painel M4 grava provedor vazio na AR e o viés do analito fica sem provedor (a Hema foi corrigida na 52); a janela grava por cima de uma linha digitada só com a Data | src/bio/Painel.cls, mCEQForm.GravarCEQ | revisão de 04/12 (P3; comportamento já existente na Bio) | mesma guarda da Hema | média | baixo |
| BK-44 | Abas de Resumo e desvios do CEQ, trava das colunas de fórmula e cores da Avaliação/barra de \|Bias\| ainda param na linha 5001/2001 (as tabelas têm ~550 linhas) | instaladores do ADR-064/090 (faixas fixas) | Tester 04/12 (P3); longe do limite hoje | faixas pela tabela, como o Z3 da 52 | baixa | baixo |
| BK-45 | Hema: "controllab" em minúsculas digitado na M4 do Painel volta ao valor gravado sem mensagem (pela lista não acontece) | src/hema/Painel.cls | Tester 04/12 (P3) | aceitar sem diferenciar maiúsculas ou avisar | baixa | baixo |
| BK-46 | Aviso no Painel quando o analito usa Controllab e o mapa W:Y não tem o nome dele (hoje só "SEM EP") | mEQA / Painel | Tester 04/12 (T52-2); por ora, instrução no GUIA | aviso explícito | média | baixo |

## BK-47 — DP/CV de valores idênticos com ruído de ponto flutuante (09/12/2026)
- Componente: cálculo de DP do período (Estatística/Painel). Com n valores iguais o DP sai ~1e-7 (CV ~1e-6 %) em vez de 0.
- Justificativa do adiamento: invisível na tela (0,00), sem efeito em ET/Sigma/Westgard; mexer no cálculo exige ADR e autorização.
- Benefício: DP exato 0. Prioridade futura: P3. Risco: baixo (trocar por fórmula de dois passos).
- **Decisão do usuário (10/12/2026): NÃO MEXER** — irrelevante. Fica registrado só como conhecimento; não implementar.

## BK-48 — Simplificar a paleta e o desenho dos blocos da aba Analitos (10/12/2026)
- Componente: `mLotesBlocos.FormatarBloco` (cores do cabeçalho, das faixas N1/N2/N3 e das especificações).
- Sugestão do usuário: colorir só o essencial, para facilitar a construção e a manutenção.
- Justificativa do adiamento: feature freeze. O bloco de um lote novo já sai idêntico aos outros, porque toda a
  formatação está num só lugar e o ADR-112 N01 o prova. Simplificar exigiria reformatar os blocos existentes nos dois
  produtos e rever os testes de formatação.
- Benefício: menos código de formatação e tela mais limpa. Prioridade futura: P3. Risco: baixo a médio (só aparência,
  mas toca todos os blocos).

## BK-49 — Arestas do ADR-113 (cadastro central e profissionais), 10/12/2026

Achados P3 da revisão adversarial do ADR-113. Nenhum impede o uso.

| ID | Melhoria | Componente | Justificativa | Benefício | Prioridade futura | Risco |
|---|---|---|---|---|---|---|
| BK-49a | Assinatura "mudou" é recolada a cada ATUALIZAR mesmo quando a imagem não mudou, se a linha mudou de posição | mUsuariosCentral.AtualizarProfissionais | revisão 10/12 (P3); só custo de tempo | comparar pelo login, não pela posição | baixa | baixo |
| BK-49b | USUARIOS_LEITURA pode apontar para a cópia temporária já apagada depois do ATUALIZAR | mUsuariosCentral | revisão 10/12 (P3); só texto informativo | gravar o caminho do central | baixa | baixo |
| BK-49d | CAMINHO_USUARIOS só é gravado quando o central não está na pasta do QC | instalar_adr113.py | revisão 10/12 (P3) | gravar sempre | baixa | baixo |

## BK-50 — Pendências do ADR-114 (11/12/2026)

| ID | Melhoria | Componente | Justificativa | Benefício | Prioridade futura | Risco |
|---|---|---|---|---|---|---|
| BK-50a | Média/DP como alvo sem sair do Painel (o botão "✎ Média/DP deste lote" abre a aba Analitos) | mApp.IrParametrosDoAnalito / seção de alvos do Painel | o usuário pediu em 11/12 para não mexer agora e decidir depois como quer | registrar alvo sem trocar de aba | média | médio (regra de origem do alvo, ADR-102/111) |
| BK-50b | Depois de devolver a vista (VoltarVista), religar o vigia de zoom e o AjustarGraficos se a aba ou a pasta tinha mudado | mUI.InativarPontoUI | revisão 11/12 (refutada como defeito; só se o desvio real envolver outra pasta) | gráficos reencaixados após uma troca de janela | baixa | baixo |
| BK-50c | Estender o rosa do Insatisfatório à aba Estatística (L/M) | instalar_adr101.py | o pedido foi só o Painel | mesma cor nas duas abas | baixa | baixo |
