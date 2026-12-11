# QC_INI — Guia de uso (implantação, outubro/2026)

QC_Hematologia.xlsm e QC_Bioquimica.xlsm · origem dos resultados: DB_SEAC (interfaceamento SIPEC), que a tarefa
agendada atualiza a cada 2 minutos.

## 1. Rotina diária

1. Abra o QC e faça o login.
2. Clique em **⟳ ATUALIZAR DADOS**. Leva de 15 a 25 segundos (ADR-079; antes, 2 a 4 minutos). A mensagem final
   diz quantos resultados novos entraram e a **data do resultado mais recente recebido** — se ela estiver velha, o
   problema está no DB_SEAC ou no SIPEC, não no QC.
3. No **Painel**, escolha o analito pelas setas ou pela lista. Os gráficos de Levey-Jennings mostram os níveis lado a
   lado.
   - **Trocar de lote (H3):** se o filtro atual não mostra nada do lote escolhido (outro ano, outro equipamento, analito
     que o lote não tem), o Painel ajusta sozinho o período ("Tudo"), o equipamento e o analito. A barra de status diz
     o que mudou.
   - **Eixo X = corrida do lote (ADR-080):** cada nível tem a sua sequência 1, 2, 3... desde o primeiro resultado
     daquele lote (cada passagem do controle é uma corrida, mesmo à noite). Trocou de lote, recomeça do 1. Com filtro
     de período, aparece o número real da corrida no lote.
4. Passe o mouse num ponto do gráfico. Aparecem o **ID**, a corrida (RUN), a data/hora e o valor. Nos pontos já
   inativados (X vermelho) aparece também **INATIVADO**.
5. Confira o Status da corrida, as regras de Westgard violadas e o histórico do analito. As regras do mesmo nível (2-2s
   entre corridas) olham os resultados ativos seguidos daquele nível, mesmo com corrida só de outro nível no meio
   (ADR-083; ver a seção 2).
6. Olhe a aba **QA_INTEGRACAO**:
   - **ERRO**: precisa de ação;
   - **ALERTA**: o sistema protegeu o dado, mas alguém deve olhar;
   - **INFO**: só registro.

## 2. Inativar um resultado (não conforme / repetição) — ADR-081

**Pelo gráfico (o jeito simples):**

1. No Painel, dê **duplo clique** (ou clique com o botão direito) no ponto.
2. Abre a janela **Inativar o resultado ID …** com o analito, o nível, a corrida, a data/hora, o valor e o lote —
   confira que é o ponto certo.
3. **Escreva o motivo** com suas palavras (ADR-084: texto livre; Enter muda de linha; acentos e símbolos valem). O
   botão só habilita com o motivo escrito. A caixa **Mostrar como X vermelho no gráfico** já vem marcada; desmarque
   se o resultado não deve aparecer no gráfico.
4. Clique em **Inativar**. Uma janela mostra as etapas ("Etapa k de 7") enquanto o gráfico se atualiza; no fim
   aparece "✓ ID … inativado" e você continua no Painel. Não precisa clicar em ATUALIZAR.

**Reativar:** duplo clique no **X vermelho** → janela **Reativar** → motivo → **Reativar**. Resultado inativado sem X
(caixa desmarcada) não aparece no gráfico: reative pela aba Inativar (apague a linha e clique em ATUALIZAR).

**Como as corridas ficam:** a corrida do lote conta só os resultados **válidos**. Se a ID 54565 era a corrida 3 e foi
inativada, o resultado seguinte passa a ser a corrida 3 — o gráfico continua 1, 2, 3… sem lacuna. O X vermelho fica
**entre** as corridas vizinhas (ex.: entre a 2 e a 3), sem número. O resultado é sempre identificado pela **ID**, que
nunca muda; a dica do ponto mostra a corrida, a ID e o RUN do dia. Reativar devolve a numeração exatamente como era.

**Atenção — na Bioquímica, inativar ou reativar pode mudar o veredicto de corridas POSTERIORES do mesmo nível
(ADR-083).** As regras de Westgard do mesmo nível comparam os resultados **ativos seguidos** daquele nível: o 2-2s liga
dois N1 seguidos acima de +2DP mesmo que haja uma corrida só do N2 entre eles. Por isso:

- inativar um N1 que estava entre dois N1 acima de +2DP **cria** um 2-2s na corrida seguinte (que pode já ter sido
  liberada) e ela vira REJEITADO;
- reativar esse N1, ou digitar entre os dois um manual **dentro de ±2DP**, **desfaz** o 2-2s (um manual acima de +2DP
  forma outro 2-2s).

Na **Hematologia** as regras do mesmo nível são só complementares: aparecem na aba Eventos_Westgard como COMPLEMENTAR,
mas nenhum veredicto muda.

A regra oficial que entra ou sai fica no **Audit_Log**, com o RUN, o analito, o nível e a regra:
WESTGARD_EVENTO_NOVO / WESTGARD_EVENTO_REMOVIDO quando a corrida já tinha sido avaliada (o parecer começa com
`[RETROATIVO]`) e WESTGARD_EVENTO_CORRIDA_NOVA quando a regra disparou numa corrida nova (rotina). **A trilha cobre
todos os lotes e, na Bioquímica, os dois equipamentos** — não só o que está no Painel: o sistema guarda uma foto das
regras oficiais de cada lote × equipamento (aba técnica oculta) e, a cada ATUALIZAR ou inativação pelo gráfico, audita
o lote cujo resultado mudou (inclusive o inativado pela aba Inativar, de qualquer lote). Não precisa trocar o lote do
Painel antes de inativar. Depois de inativar, confira o status das corridas seguintes do mesmo nível no Painel.
As regras entre níveis (R-4s, 2-2s e 2 de 3 dentro da corrida, 4-1s, 3-1s, 8x e 6x oficiais) continuam pela corrida do
dia.

**Pela aba Inativar (quem preferir digitar):** na próxima linha livre, digite a **ID** (o analito se preenche
sozinho), marque ou não **Registrar-LJ** (X vermelho), escreva o **motivo** e clique em ⟳ **ATUALIZAR DADOS**.

- O resultado não é apagado: continua na base, com PARTICIPA = NÃO, e a trilha de auditoria registra data, usuário,
  motivo e a corrida que ele tinha.
- Se o ID não for do analito informado, o QA acusa (E10) e a inativação não é aplicada.
- Quem pode inativar: qualquer usuário com login (a chave PAPEL_MIN_INATIVAR da aba Cfg_Integracao restringe a um
  papel mínimo, se o laboratório quiser).

## 3. Digitar um resultado (falha do interfaceamento)

1. Na aba **Digitar Resultados**, preencha data, hora, **equipamento**, lote, nível, analito, resultado e motivo. O ID
   (MAN_0001…) é gerado sozinho. Equipamento vazio recebe o do Painel e fica em **âmbar**, com a nota "Preenchido pelo
   Painel com …: confira": na Bioquímica há dois DIMENSION, então confira (ou escolha o certo na seta da célula)
   antes de atualizar. Equipamento, matriz e motivo se escolhem na seta da célula (um item por linha, ADR-095)
   (ADR-090). Para aproveitar a digitação, selecione a linha **de ID até MOTIVO** (arraste do ID ao MOTIVO), copie
   (Ctrl+C) e cole (Ctrl+V) na coluna ID da próxima linha livre. A linha colada **ganha um ID novo** sozinha (um aviso
   diz qual). Troque o que for diferente antes de atualizar e **use a hora real** da nova dosagem: com a mesma data,
   hora, nível e analito de outra linha, ela fica repetida (CONFLITO_MANUAL), mesmo com outro resultado (ADR-096 e
   ADR-097). Não copie a linha inteira (clicando no número da linha): as colunas de USUARIO a DETALHE são do sistema, e
   o Excel recusa com um aviso de planilha protegida. Não é preciso senha: basta copiar de ID até MOTIVO.
   Para corrigir um manual, corrija os campos na própria linha. Uma linha apagada pode ser usada de novo: o próximo
   manual digitado nela fica com o seu nome e a sua hora (ADR-097). Recortar (Ctrl+X) de ID até MOTIVO e colar em
   outra linha (vazia ou não, inclusive subir um bloco para fechar um buraco) leva o manual junto: um manual que já
   entrou no sistema continua no nome de quem o lançou, com o SUBSTITUI_ID dele (ADR-098). O SUBSTITUI_ID vai junto
   (não o recorte sozinho antes: mova ID até MOTIVO primeiro). Um manual recortado antes do ATUALIZAR DADOS fica no
   nome de quem moveu.
2. Atualize e confira o STATUS (e a coluna DETALHE):
   - **ATIVO** = entrou na estatística;
   - **CONFLITO_MANUAL** = o mesmo resultado já veio pelo interfaceamento (mesma chave, até 30 min) e vale o
     automático. O manual fica guardado, fora do cálculo. Para o manual valer no lugar dele, use o SUBSTITUI_ID
     (abaixo). Também fica CONFLITO_MANUAL o manual que repete data, hora, nível e analito de outro manual (vale o
     primeiro): corrija a HORA se for outra dosagem, ou apague a linha repetida. Não inative o outro (ADR-097);
   - **DETALHE "ID fora do padrão"** = o ID não é MAN_ e um número (por exemplo, o número do interfaceamento digitado
     no ID). Apague o ID: um novo é gerado (ADR-097);
   - **MANUAL_INCOMPLETO** = falta campo (o DETALHE diz qual). Data ou hora que não existe (31/02, 25:00), mesmo
     colada, também cai aqui (ADR-088);
   - **IMPLAUSIVEL** = resultado ≤ 0 (manual ou do interfaceamento): fica fora da estatística, do gráfico, do
     Westgard, do Sigma e da incerteza, e o QA lista o ID (A11). Confira no equipamento; se for erro, registre o
     motivo na aba Inativar (ADR-088).
   - Equipamento, matriz e analito digitados em minúsculas (ou com espaço nas pontas) passam sozinhos para a grafia do
     cadastro ("glicose" → "Glicose").

**Substituir um resultado do interfaceamento pelo manual (ADR-082 — por escolha, nunca sozinho):**

1. Passe o mouse no ponto do gráfico e anote o número do **ID** do resultado que vai ser substituído.
2. Na próxima linha livre da aba **Digitar Resultados**, digite primeiro esse número na coluna **SUBSTITUI_ID** (a
   última). Equipamento, lote, nível, analito, data e hora se preenchem sozinhos com os do resultado indicado (só o que
   estiver vazio). Se o ID não existir, aparece um aviso e nada é preenchido. Se algum desses campos já estava
   preenchido com outro valor (por exemplo o equipamento padrão), aparece um aviso dizendo qual: corrija-o, senão nada
   é substituído (QA E12 "tem outra chave").
3. Digite o **RESULTADO** correto e o **MOTIVO** (obrigatório para substituir) e clique em ⟳ **ATUALIZAR DADOS**.
4. Confira: o manual fica **ATIVO** (DETALHE "substitui o resultado do interfaceamento …"); o automático fica
   **SUBSTITUIDO_MANUAL** — guardado na base, fora da estatística e do gráfico, sem corrida. A dica do ponto mostra
   "ID MAN_0007 (substitui 54565)". A aba QA_INTEGRACAO registra a troca (INFO **I04**: os dois IDs, os dois valores, a
   diferença e o motivo) e o Audit_Log grava RESULTADO_SUBSTITUIDO_POR_MANUAL.

- Só vale o ID de um resultado do **interfaceamento** com o **mesmo** equipamento, matriz, lote, nível e analito, que
  não seja retransmissão e que nenhum outro manual já substitua. Fora disso nada é substituído e o QA dá **ERRO E12**
  dizendo por quê. Dois manuais para o mesmo ID: vale o primeiro; o segundo fica CONFLITO_MANUAL.
- Resultado do interfaceamento **sem valor** ou **sem data/hora** também pode ser substituído (é o caso típico).
- Resultado já **inativado** pelo usuário continua **INATIVADO** (X vermelho e não conformidade preservados); o manual
  vale do mesmo jeito. O inativado não ganha corrida própria: o X vermelho aparece na corrida do manual e nenhuma
  outra corrida do dia muda (nem se você inativar ou reativar o automático depois).
- O manual entra na corrida pela **própria** data/hora (a que se preencheu sozinha é a do resultado substituído). Se
  você mudar a hora para fora do bloco dos outros níveis (mais de 10 min), ele abre uma corrida própria e as seguintes
  do dia andam +1.
- **Inativar o manual NÃO traz o automático de volta** (a janela de inativar avisa). Para voltar ao automático,
  apague o SUBSTITUI_ID (ou a linha do manual) e clique em ATUALIZAR DADOS; o Audit_Log grava
  SUBSTITUICAO_POR_MANUAL_DESFEITA. Se o automático também estava inativado, reative-o (o I04 diz isso).
- Digitou o manual errado, inativou-o e digitou outro com o mesmo SUBSTITUI_ID? O primeiro continua substituindo e o
  segundo fica CONFLITO_MANUAL (o QA E12 explica): apague o SUBSTITUI_ID do primeiro e atualize — o segundo passa a
  valer (Audit_Log: SUBSTITUICAO_POR_MANUAL_ALTERADA).
- Corrigir depois o valor ou a hora de um manual fica no Audit_Log (RESULTADO_MANUAL_ALTERADO).
- Manuais antigos (sem SUBSTITUI_ID) continuam como estavam: nada muda no histórico.
- **Lote de urina (ADR-091/093):** o material é definido pelo **lote**, conforme a tabela de lotes (aba Cfg_Integracao, `tblLotesMaterial`). Se você digitar o manual num lote de URINA escolhendo o analito de soro (ex.: lote 6354 + "Creatinina"), o sistema lança no analito de urina que o equipamento usa (ex.: CRE2). A coluna DETALHE mostra a troca, e o QA registra o I05. Se não houver um analito de urina único para aquele nome, o manual fica fora da estatística (A13): corrija o ANALITO ou o LOTE.

## 4. Especificações de qualidade (aba Especificações, nos dois QCs)

A antiga aba Analitos agora se chama **Especificações**. Ela guarda:
- o catálogo de analitos;
- o desempenho (Q) e a fonte do ETp (S);
- a **biblioteca anual** de especificações, nas linhas 46–89 (2025 a 2029): CLIA ETp, VB-CVi, VB-CVg, FAB ETp e FAB
  CVTp de cada ano.

A coluna **S** escolhe a especificação de cada analito:
- **CLIA** usa a coluna K;
- **VB** (variação biológica: CVi e CVg nas colunas O e P, desempenho na Q) usa a coluna R;
- **FAB** usa a coluna M;
- **Sem especificação do CLIA ou VB**: para o analito sem nenhuma das três. O ETp e o Sigma ficam "-", o plano de CQ
  mostra **todas as regras de Westgard** e o Painel avisa. As regras de controle adotadas e a frequência do CQ são
  definidas internamente pelo serviço, fora do sistema. A
  escolha é do profissional; nenhum analito muda sozinho (ADR-104).

A coluna T mostra o ETp em uso. "-" = especificação não cadastrada, e nesse caso o Sigma fica "-".

As colunas K..P mostram as especificações dos **anos de referência do lote em análise** (o do Painel). **S2** é o ano
padrão de lote novo.

**Hematologia:** a biblioteca de 2025 recebeu os valores que estavam digitados na tabela. Os anos 2026–2029 ficam para o
laboratório preencher (ADR-075).

## 4b. Média/DP e limites de cada lote (aba Analitos, um bloco por lote — ADR-074)

- **Um bloco por lote do cadastro.** Lote e validade vêm da Configuração; lote novo ganha o bloco sozinho.
- **Material do lote** (Configuração, coluna F, ADR-099): soro, urina... (a lista é a das matrizes do de/para).
- **QC não monitorado por esse sistema** (Configuração, coluna G, ADR-114): escolha **X** no lote que você não acompanha por este sistema e ele deixa de cobrar a data de validade (somem as mensagens do login e do ATUALIZAR). Os resultados do lote continuam no Painel, no LJ e no Westgard. Apagar o X volta a cobrar. Fica na trilha.
  O material vale para TODOS os resultados do lote, do interfaceamento e manuais, a partir do próximo ATUALIZAR; o
  sistema mostra antes quantos resultados mudam e pede confirmação. Vazio = padrão do equipamento. Material fora da
  lista (ex.: líquor) precisa antes de linhas no de/para.
- **Alvo do laboratório** (ADR-100, aplicado uma vez pelo desenvolvimento em 23/11/2026): Média e DP de cada lote
  com 20 ou mais resultados = os primeiros resultados ativos do lote. A origem fica no bloco ("CIQ dd/mm/aaaa:
  alvo do laboratório..."). Desde o ADR-102 o alvo é escolhido pelo analista no Painel (seção 4c); o botão CIQ
  (20 primeiros) do bloco e a digitação continuam.
- **Abrir e recolher:**
  - ▼/▶ abre ou recolhe um bloco;
  - na linha 1, **Abrir todos** e **Recolher todos**;
  - **Lote em análise ▸** vai ao bloco do lote do Painel;
  - **Especificações ▸** abre a biblioteca.
- **Média/DP:** digite nas células amarelas (E:J) do bloco do lote. São valores, sem fórmula. Grava na hora, com trilha
  (a LotesStore é onde o sistema guarda e lê).
- **Valores de TESTE (15/10/2026):** os lotes que não tinham Média/DP receberam a **média dos próprios resultados** e
  **DP = 1,5 × o do lote em uso**, só para os limites aparecerem.
  - A LotesStore marca esses valores por nível (colunas TESTE_N1..N3).
  - O resumo do bloco avisa "contém valores de TESTE".
  - Desde o ADR-084 (28/10/2026, pedido do laboratório) o Painel **não mostra mais "(alvo TESTE)"**: o status traz só
    o veredito. Quem sabe que o lote está com valores de TESTE é o resumo do bloco (aba Analitos) — confira antes de
    liberar com um lote novo.
  - **Substitua pelos valores corretos**: basta digitar por cima. A marca sai do nível quando a Média e o DP de
    teste foram trocados (trocar só um deles mantém o aviso).
  - Os limites (Média ± 1, 2 e 3 DP), o CV, o ET e o Sigma do lote aparecem ao lado.
  - O gráfico do Painel usa esses valores quando o lote é escolhido em H3.
  - **Lote sem Média/DP = gráfico sem limites e Westgard sem avaliar.**
  - O botão **Preencher vazios pelo CIQ (20 primeiros)** do bloco calcula só o que está vazio. Revise os valores.
- **Linhas do alvo antes da 1ª corrida (ADR-078):** com a Média/DP digitada, o gráfico mostra a média e as linhas
  −3DP..+3DP mesmo sem nenhuma corrida no período ou na base. Sem corrida, o eixo vai de 0 a 21 corridas. Confira o
  alvo antes da 1ª corrida do lote novo.
- **Status de cada nível no Painel (J7..):**

  No J7.. aparece a forma curta (para caber na célula); a forma longa, entre parênteses, aparece no resumo do Q4.

  | Status | O que quer dizer |
  |---|---|
  | OK / REJEITADO | veredito do Westgard no período |
  | SEM MÉD/DP (SEM MÉDIA/DP) | o nível não tem Média/DP no bloco do lote: sem linhas e sem Westgard |
  | AGUARDA 1ª (AGUARDANDO 1ª CORRIDA) | o lote ainda não tem resultado; as linhas mostram o alvo cadastrado |
  | SEM CORRIDA (SEM CORRIDA DESTE ANALITO) | o lote tem resultados, mas não deste analito neste equipamento |
  | PER. VAZIO (SEM CORRIDA NO PERÍODO) | há corridas, mas nenhuma no período do filtro |
  | SEM PONTO (SEM PONTO NO PERÍODO) | este nível não tem ponto no período |
  | DESATUAL. (DESATUALIZADO) | o motor ainda está no lote, analito ou equipamento anterior (aguarde ou troque de novo) |
  | BASE VAZIA (BASE SEM DADOS) | a base de resultados está vazia ou não carregou: use ATUALIZAR DADOS |

- **Trocar de lote no Painel não grava nada:** só mostra. Quem grava é a digitação no bloco (ou na Especificações).
- **Filtro ajustado:** se o lote escolhido não tem resultado no filtro atual, o Painel ajusta o período, o analito ou,
  na Bioquímica, o equipamento. O aviso aparece em H4 e abaixo dos gráficos. Ao voltar ao lote em uso, o filtro de
  antes volta sozinho. Se você mexer no filtro, vale o que você escolheu.
- **Limitação:** a Média/DP é por lote × analito. Os dois DIMENSION usam o mesmo alvo do lote.
- **Média digitada longe dos pontos achata o eixo** de propósito: o eixo sempre mostra o alvo e os pontos.
- **Ano de referência:** abaixo da tabela de cada bloco ficam o **CLIA** (D:E) e a **Variação Biológica** (J:K).
  - O ano escolhe as especificações do bloco e, com elas, o ETp, o ET e o Sigma daquele lote.
  - Lote novo nasce com o ano padrão (Especificações S2).
  - A troca de ano fica na trilha de auditoria.
- **Registro:** cada gravação fica no `LotesStore` com a especificação do lote naquele momento (fonte, "CLIA aaaa · VB
  aaaa", ETp, CVTp), data, usuário e origem. Esse é o histórico de limites de cada lote.

## 4c. Alvos do laboratório e referência da bula/Unity (Painel, rodapé a partir da linha 97 — ADR-102)

A regra do laboratório: Média e DP **próprios**, calculados pelo CIQ. A bula/Unity é só vigilância à parte.

1. **Apuração (linhas 97–103).** Escolha o **Lote** (B98, obrigatório), **De** (E98) e **Até** (G98); o analito é o
   do Painel (C3). A tabela mostra, por nível, N, Média, DP e CV% dos resultados **ativos** do lote no período (todos os
   equipamentos; na tela, datas vazias = sem limite; **para gravar, De e Até são obrigatórias**) e a Média/DP gravados hoje. Mudar lote ou datas **não grava nada**.
   - Regra do N: **< 2 bloqueia** · **2 a 19 não recomendado** (grava só como TEMPORÁRIO, com uma 2ª confirmação) ·
     **20 a 89 aceitável** · **≥ 90 ideal**.
2. **Transferir (botão "Aplicar Alvos ao Lote").** O sistema pergunta o que gravar: **1 = Média e DP** (padrão),
   **2 = só a Média**, **3 = só o DP**. Cancelar não grava. Só o campo escolhido muda; o outro fica como está. A escolha
   fica na origem (`MANUAL ... [MEDIA+DP]`, `[MEDIA]` ou `[DP]`) e no Audit_Log. Os valores ficam fixos na LotesStore.
3. **Exceção temporária (linhas 105–111): valores digitados.** Só no **início de um lote**, enquanto o laboratório ainda
   não tem os próprios valores.
   - As células ficam **cinza e trancadas**. Clique em **"Liberar digitação manual"**, leia o aviso
     e confirme (fica no Audit_Log).
   - Por nível: **Média (bula)**, **DP**, **Origem do DP** (Lote anterior / Bula) e **Lote anterior**. Ao digitar o lote
     anterior, o DP desse lote vem sozinho da LotesStore (pode corrigir). Preencha a **Justificativa** (B110).
   - **"Gravar valores manuais"**: exige justificativa e números maiores que zero, pede confirmação e grava só o que foi
     preenchido (origem `EXCECAO TEMPORARIA ...`). Depois as células são limpas e trancadas de novo.
   - Trocar o lote ou o analito, abrir ou fechar a pasta também trancam de novo.
   - Enquanto o alvo for temporário (exceção ou N < 20), a **Origem atual** fica **amarela**: "temporário: substituir
     pelos valores do laboratório". Substitua pelo "Aplicar Alvos ao Lote" assim que houver resultados suficientes.
4. **Referência da bula / Unity (linhas 113–154).** Digite, por analito e nível, a **Média**, o **LI** e o **LS** do
   lote da seção (B98) e a fonte. **Nunca grava na LotesStore** nem muda status, Westgard, LJ ou liberação.
5. **Observações automáticas (linhas 156–173).** Todo resultado ativo do lote abaixo do LI ou acima do LS vira uma
   observação PENDENTE, com alerta só quando é nova (também no fim do ATUALIZAR). Corrigido o limite, a pendente que
   deixou de estar fora sai sozinha (RETIRADA).
6. **Parecer técnico (linhas 175–181).** Escreva a razão da ciência e a conduta (A176) e clique em **"Registrar parecer"**: fica registrado com usuário e data/hora e dá ciência a todas as pendentes do lote.

## 5. Controle externo (CEQ) e Sigma (aba Estatística)

### Filtro único do Painel e da Estatística (ADR-105, entrega 51)

- Lote, Ano, Período, De e Até são **um filtro só**. Pode mudar no Painel ou na Estatística: a outra aba acompanha na hora.
- Na Estatística, mude **um campo de cada vez**. Uma entrada inválida não altera o filtro.
- Escolher só o **Ano**, com Período em "Tudo" ou "Personalizado", aplica o ano inteiro.
- O período muda n, Média, DP, CV, ET e margem. **Não muda** Sigma, classe, plano de CQ, viés do CEQ nem incerteza.
- Painel com o Lote vazio (TODOS): a Estatística mostra só o lote em uso.
- **Até em âmbar:** a data esconde os últimos resultados do lote em análise. Escolha "Tudo (sem filtro)" em Período.

**Bias do CEQ.** O programa (CAP ou Controllab) é escolhido **por analito**, nos dois produtos, na célula M4 do Painel
("Controle externo (EQA)"); a escolha fica na coluna AR das especificações (ADR-107). CAP e Controllab nunca se
misturam. As opções:

| Ano | Rodada | Bias |
|---|---|---|
| qualquer | uma rodada da lista | só aquela rodada |
| um ano (ex. 2025) | TODAS | as rodadas daquele ano juntas (sem dado no ano = SEM EP) |
| TODOS | TODAS | as rodadas de todos os anos juntas |

A célula K5 diz o que entrou: rodadas e linhas. O R4 da Estatística escolhe só o programa do resumo das rodadas (K5) e
do BI; o viés de cada analito segue a M4 do Painel.

**Antes de usar o Controllab:** o ADM cadastra o nome de cada analito do Controllab no mapa de analitos da aba EQA_Base
(colunas W:Y: provedor, nome no relatório do provedor, nome no QC_INI). Sem esse nome, o resultado do Controllab entra
na EQA_Base mas **não entra no viés**, e o analito com Controllab na M4 mostra "SEM EP". Em 04/12/2026 o mapa só tinha
nomes do CAP.

**Registrar o CEQ (janela).** No resumo do CAP ou do Controllab, clique em **Registrar resultado do CEQ** (é preciso
estar com o login feito). Preencha na ordem do relatório: rodada → analito e amostra → seu resultado, **valor-alvo**, SD
e nº de laboratórios → avaliação. Use o nome do analito da lista: a janela mostra para qual analito do QC_INI o
resultado vai e avisa (em âmbar) quando ele não entra no bias. Sem valor-alvo, a amostra é gravada, mas **não entra no
bias** (a janela pede confirmação); sem SD e nº de laboratórios, a incerteza não sai. **Salvar e próximo** grava e
consolida a EQA_Base (15 a 25 s).

**Corrigir ou excluir um CEQ.** Selecione o registro em "Registros desta rodada" e clique em **Corrigir selecionado**
(o registro volta aos campos; "Salvar correção" grava na mesma linha) ou **Excluir selecionado** (pede confirmação). As
duas ações ficam no Audit_Log e consolidam a EQA_Base sozinhas.

**Digitar direto nas abas EQA.CAP_Dados e EQA.Controllab_Dados (qualquer usuário logado, ADR-107).** Digite na última
linha, que fica sempre vazia; ao digitar nela, a tabela ganha outra linha vazia, o Provedor vem sozinho e as fórmulas
vêm junto. A coluna **Data** (Y, dd/mm/aaaa, até hoje) é obrigatória: a linha sem data fica em âmbar e o Z5 conta
quantas faltam. Uma linha por vez (colar várias linhas de uma vez é recusado). A janela continua sendo o caminho com
todas as conferências (resultado repetido, ano com 4 dígitos, SD negativo): na digitação direta, confira a contagem de
repetidos no topo da aba depois de consolidar.

**Edição direta.** A célula **Z3** da aba avisa "HÁ EDIÇÃO NÃO CONSOLIDADA"
até o botão **Consolidar** da EQA_Base ou o **⟳ ATUALIZAR DADOS** (os dois levam a edição ao bias). As colunas de
fórmula (Bias, |Bias| e as de apoio) recusam digitação; se uma delas for sobrescrita mesmo assim (colando), o Z3 avisa
"FÓRMULA SOBRESCRITA" e o Audit_Log registra: restaure a fórmula copiando de outra linha da coluna (ADR-090).

**CV do Sigma.**
- É o **CV pooled** do CIQ: lotes com n ≥ 20, combinados pelos graus de liberdade.
- A janela padrão é de **6 meses**, terminando no último resultado. Ela fica na linha 11 da Estatística e pode ser
  mudada para 7, 8, 9 meses ou mais.

**Sigma.** Sigma = (ETp − |Bias|) / CV pooled. O "Sigma do plano" no Painel usa esse valor e avisa quando algum nível
ficou sem Sigma.
- O Sigma do Painel (I7..) é o **mesmo** da Estatística (coluna L). Quando |Bias| passa do ETp, o Sigma mostra **0**
  (Insatisfatório), nunca um número negativo (ADR-101).
- **Cores e classe** (número e texto; Painel I e "Classe Sigma" em J, Estatística L e M). A legenda fica no Painel
  (V5:X8, à direita da tabela do Westgard), com a regra de CQ sugerida de cada faixa; ela é só informativa e não muda as regras que rodam:

  | Sigma | Classe | Cor |
  |---|---|---|
  | σ ≥ 6 | Excelente — Classe mundial | verde-escuro |
  | 5 < σ < 6 | Excelente | verde |
  | 4 < σ ≤ 5 | Bom | verde-claro |
  | 3 ≤ σ ≤ 4 | Marginal | amarelo |
  | σ < 3 | Insatisfatório | Painel: rosa claro com letra escura (ADR-114; o vermelho fica para o REJEITADO do Westgard) · Estatística: vermelho-escuro |

  A regra de CQ sugerida segue as mesmas fronteiras: 4,00 usa a do Marginal e 5,00 a do Bom (ADR-104).

**Ao registrar o CEQ** a janela avisa antes de gravar (ADR-099):
- **avaliação não reconhecida** (ex.: "Adequado"): a amostra NÃO entra no bias; use a avaliação do relatório do
  provedor (Aceitável / Inaceitável);
- **ano da rodada depois do Ano EP** (Estatística N4): a rodada só entra no bias quando o Ano EP for esse ano ou
  TODOS. Quando começar o CEQ de 2026, troque o N4 para 2026 (ou TODOS).

**Incerteza de medição** (Nordtest, ADR-067).
- Usa só o CIQ (12 meses) e o CEQ, sem certificado de calibrador.
- Sem CEQ suficiente para o analito, o U não é estimado, e a coluna "Situação" diz o motivo.

## 6. O que o laboratório mantém

- **CEQ:** registre cada rodada pela janela **Registrar resultado do CEQ** (seção 5), com o **valor-alvo, o DP do
  grupo e o nº de laboratórios** de cada amostra. Sem o alvo, a amostra não entra no bias; sem os outros dois, a
  incerteza não sai. Correção e exclusão: **Corrigir selecionado** / **Excluir selecionado** na mesma janela.
- **Cadastro:** ETp, CVI e CVG de analito novo e da biblioteca de cada ano (Bioquímica: aba Especificações);
  **Média/DP e anos de referência de cada lote novo** (seção 4b).
- **Lote novo de urina (ou de outro material):** cadastre-o na `tblLotesMaterial` (aba Cfg_Integracao, regra MATRIZ) **antes** do primeiro uso. Sem a regra, o sufixo digitado no ID da amostra decide o material, e um erro de digitação mistura urina no soro. Use a regra FORA_DO_CQ para um lote digitado errado e a SO_ANALITOS para um lote de um único analito (ex.: PCR).
- **Investigação do CV:** revisar os IDs de `estudos/cv_suspeitos_<produto>.csv` (relatório
  `estudos/CV_INVESTIGACAO_2026-10-13.md`) e inativar os não conformes com motivo.

## 7. Itens que ficam com o laboratório (senhas não ficam com o desenvolvimento)

- **Senha do projeto VBA:** no Excel, Alt+F11 → Ferramentas → Propriedades de VBAProject → Proteção → "Bloquear projeto
  para exibição" e a senha. Salve e reabra.
- **Senha de proteção das abas:** a senha atual está no código público do repositório desde as versões anteriores.
  Para trocá-la:
  1. altere a constante `SENHA` em `instalar_integracao.py` e nos testes;
  2. faça uma entrega (`entregar.py`);
  3. não publique a senha nova no GitHub. Use uma variável de ambiente; o desenvolvimento pode preparar isso se for
     pedido.

## 6b. Registrar uma calibração pelo ID (aba Registros — ADR-084)

1. Na aba **Registros**, coluna **K (ID do resultado)**, digite o ID do resultado de controle medido logo depois da
   calibração (ex.: `BIO-365293`, ou só `365293`).
2. A linha se preenche sozinha: data/hora, analito, nível "Todos", RUN, "Foi calibrado? = Sim", responsável e
   equipamento (coluna L). Escreva a observação na coluna G, se quiser.
3. No Painel, o ícone de calibração aparece **na média do lote** de cada nível, nas corridas desse dia, só no gráfico
   daquele equipamento.

ID inexistente, com formato errado ou já registrado é recusado com o motivo, e a célula volta vazia. Para desfazer,
limpe a linha. "Foi calibrado? = Sim" digitado à mão continua valendo, para todos os equipamentos.

## 6c. Profissionais, senhas e assinatura (cadastro central — ADR-084)

- **Onde se cadastra:** só no arquivo **QC_INI_cadastrar usuários.xlsm**, botão **CADASTRAR / REDEFINIR SENHA**. Toda
  gravação pede o login e a senha de um **ADMIN**.
- **Primeiro acesso:** o ADMIN da tabela define a própria senha, informando o login dele também em "Autorização".
- **Senha:** gravada só como hash PBKDF2-SHA256 com salt; ninguém consegue lê-la. Esqueceu: o ADMIN define outra.
- **Imagem da assinatura:**
  1. salve a imagem (PNG/JPG) na pasta `assinaturas`, ao lado do arquivo central;
  2. escreva o nome do arquivo na coluna ASSINATURA da linha do profissional.
- **Inativar um profissional:** login + autorização → **Inativar login**. Ele deixa de entrar e assinar, e o histórico
  fica.
- **Nos QCs:** o login lê o cadastro central sozinho. Se o arquivo central estiver fora do ar, vale a última cópia.
  Os usuários antigos da aba Usuarios continuam entrando.
- **Liberação:** ao assinar (INICIADO/FINALIZADO), a linha guarda nome, cargo, conselho, login, data e hora, e mostra a
  imagem quando houver. É assinatura **eletrônica** (login + senha + registro); não é assinatura digital ICP-Brasil.
- **Arquivo central em outra pasta:** preencha `CAMINHO_USUARIOS` na aba Cfg_Integracao de cada QC.

## 7b. Registro de cada atualização (aba Sync_Log — ADR-079)

Cada ATUALIZAR DADOS deixa uma linha na aba **Sync_Log**: início e fim, resultado (OK, OK_SEM_MUDANCA ou ERRO),
quantos resultados foram lidos do DB_SEAC, quantos eram novos, total recebido, datas mínima e máxima do recebido,
erros/alertas do QA, o tempo de cada etapa (s) e, em falha, a etapa e o erro. Não há senha nem valor de resultado no
registro. Ficam as 2000 execuções mais recentes. A aba é só leitura.

## 8. Se algo der errado

- **ATUALIZAR DADOS falhou:** a mensagem diz a etapa. Até a etapa "validar antes de gravar", **nada foi gravado**: os
  gráficos e a Estatística continuam com a atualização anterior. A linha ERRO do Sync_Log guarda a mensagem.
- **"a Principal - Resultados cairia de X para Y linhas":** a atualização parou para não apagar resultados (trava do
  ADR-079: a tabela não pode encolher mais de 10% de uma vez). Confira as abas Digitar Resultados e Inativar. Se a
  redução for esperada, mude Cfg_Integracao **MOTOR_DADOS = PQ**, atualize uma vez e volte para **VBA**.
- **Conferir o cálculo (reconciliação) ou contornar uma falha do cálculo em VBA:** Cfg_Integracao
  **MOTOR_DADOS = PQ** faz o ATUALIZAR usar o Power Query, como antes (2 a 4 min). Os dois dão a mesma tabela. Volte
  para **VBA** depois.
- **Aba DB_ORGANIZADO (visão horizontal, só consulta):** deixou de ser refeita a cada ATUALIZAR. Para refazê-la:
  Alt+F8 → `mEtlSync.AtualizarOrganizado` → Executar (cerca de 1 min).

- **"DB_SEAC não encontrado" / ATUALIZAR DADOS falha:** veja o log diário em `AUTOMACAO_DB_SEAC\logs`. Desde
  13/10/2026, a automação restaura sozinha o último backup se o arquivo sumir; procure "RESTAURADO" no log.
- **Voltar uma versão do QC:** os backups de cada entrega ficam em `_backup_pre_integracao_<data>`, e os hashes em
  `MANIFESTO_PRODUCAO.md`.
- **Atualização sem rede (fora do laboratório):** MODO_FONTE = HISTORICO na aba Cfg_Integracao. O sistema reprocessa só
  o que já foi recebido. Volte para SEAC na rede.
