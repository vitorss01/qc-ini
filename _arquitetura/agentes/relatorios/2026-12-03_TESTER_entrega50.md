# Tester, modo VALIDAR: entrega 50 (ADR-104, commit d01bc76)

**Data:** 03/12/2026, 09:08 a 10:38. O Tester não escreveu a correção e não alterou código.

**Arquivos:** `_entrega_2026-12-02_1049`: Bioquímica `140f4e0754ef7341`, Hematologia `adb085090ae6dc0c`. No fim os dois shas
eram os mesmos, iguais aos da produção. Comparação com `producao_original`: Bio `0e600d2fd263a855`, Hema `b8c501144f1c8e0f`.
Só cópias em `%TEMP%\qcw\tester50`. Instaladores da árvore limpa: conteúdo igual ao do commit, menos 2 JSON em
`testes/resultados`. Nenhum Excel ficou aberto.

**Scripts próprios (não usam o qa_adr104):** `repro_e50.py`, `cadeia_e50.py`, `controle078.py`, `probe_f7.py`,
`probe_antigo.py`, com logs e JSON na mesma pasta. `qa_final.QA` só abre a cópia.

## Veredito

| Item | Bioquímica | Hematologia |
|---|---|---|
| 1. Plano nas fronteiras e Sigma inalterado | VALIDADA | VALIDADA |
| 2. Sem "Inadequado/Ruim/Inaceitável" no retorno do Sigma | VALIDADA | VALIDADA |
| 3. "Sem especificação do CLIA ou VB" | NAO_VALIDADA (só o topo do Painel, T50-2) | NAO_VALIDADA (só o topo do Painel, T50-2) |
| 4. D-50-1: reinstalação com a opção salva | NAO_VALIDADA (078, T50-1) | NAO_VALIDADA (078, T50-1) |
| 5. Nenhum ETp cadastrado mudou | VALIDADA | VALIDADA |

Nenhum P0 nem P1. Os dois defeitos são P2, e o mecanismo dos dois já existia na entrega 49. Eles não justificam desfazer a
troca. **O T50-1 deve ser corrigido antes da próxima instalação (entrega 51).**

`repro_e50.py`: Bio 29 PASS / 3 FAIL; Hema 28 PASS / 2 FAIL. Os 5 FAIL são o T50-2.

## Item 1: PASS nos dois

- 23 pontos: 2, 3, 4, 5 e 6, exatos e ±1e-6, mais 8 intermediários. `PlanoQC` (classe, regras, N, run size),
  `ClassificarSigma` e o oráculo próprio iguais em todos.
- 4,00 = Marginal e 5,00 = Bom (no original: Bom e Excelente).
- Ponta a ponta, com o Sigma forçado em Estatística L: M, X, Y, Z, Painel J7 e linhas 52+, Cfg B1/B2 e J11:N11 na mesma faixa.
- Em 4,00 e 5,00 exatos o N e o run size **recomendados** também acompanham a faixa nova (Bio em 4,00: N 4 → 6, run size
  200 → 45). É consequência da opção A; o cálculo não mudou.
- Sigma ausente (vazio): nada iluminado e sem aviso.
- Sigma (L14:L133) e as demais colunas A:AC idênticos ao original, com a mesma seleção. Bio: salvo, 12 e 3 meses, 58 Sigmas
  numéricos. Hema: os mesmos três e os anos 2025–2026 e 2026, 57 Sigmas.

## Item 2: PASS nos dois

- Busca em valores e fórmulas de todas as abas, no texto das formas e nos textos do VBA.
- Restam só: `QA_INTEGRACAO!A2` e `BI_Data` (previstos no ADR) e a ajuda da avaliação do CEQ em `mCEQForm` (permitida).
- Bio A57: "DESEMPENHO INSATISFATÓRIO" nas duas faixas abaixo de 3; "Plano de CQ aplicável" nas outras.

## Item 3

Testado com eventos ligados em Proteína total, Glicose e Lactato (Bio) e em WBC, PLT e RDW-CV (Hema).

- **PASS:** Estatística K, L, M, N, O, P, V, W, Y, Z e AA = "-"; X = todas as regras; 5 regras iluminadas; aviso em A57/A58;
  Painel I7 e linhas 52+ = "-".
- **PASS:** n, média, DP, CV, bias e ET do analito iguais; outros analitos iguais; Eng_Saida, Eventos_Westgard e LotesStore
  iguais; nenhum erro de fórmula novo. Na Bio, o resumo por classe confere por recontagem, e a coluna U (ordem corrida dos
  críticos) é renumerada, como esperado.
- **PASS:** trocar de analito apaga o aviso; voltar a fonte restaura Estatística, Especificações e Analitos.
- **FAIL:** ETp do topo do Painel e restauração do Painel (T50-2).

## Item 4 (D-50-1)

- **Hematologia, WBC salvo na opção e Painel em WBC:** 35 passos na ordem do `entregar.py`, 34 OK. O `instalar_adr068` passou:
  o defeito original está corrigido. O `instalar_adr078` **parou**. A cópia seguiu do 079 em diante, com o 078 pulado, até a
  blindagem, sem outra parada.
- **Bioquímica, Proteína total salva e Painel nela:** 064, 069, 068, 101, 102, 103, 104 e blindagem, 8 de 8 OK. O 078 foi
  testado à parte e também **parou**.
- A opção e as fontes dos outros analitos ficaram iguais depois de **cada** passo (lido no XML salvo).
- Estado final = instalado + opção em Estatística A:AC, Cfg_PlanoQC, Painel, Especificações e Analitos. Única diferença: a
  data e hora do texto em Painel A103 (Hema).

## Item 5: PASS nos dois

Especificações K:W e biblioteca anual (Bio 823 células, Hema 683), blocos da aba Analitos e LotesStore sem nenhum valor
diferente. No resto do arquivo só mudaram: Cfg_PlanoQC, Estatística X, Painel A57 (Bio) ou A58 e a hora do A103 (Hema), o
carimbo do Eng_Saida e, na Bio, linhas de SISTEMA no Audit_Log.

## Defeitos

### T50-1 (P2, automação): a fumaça do `instalar_adr078.py` para quando o Painel está em analito sem ETp

- **Causa:** linha 485 lê `J{6+i}`. Desde o ADR-103 essa célula é a **Classe Sigma**, vazia quando o ETp é "-"; o status foi
  para AB. Erro: `status vazio`. O correto é ler por `painel_layout.status_nivel(p, i)`.

| Caso (078 sobre cópia nova do instalado) | Bio | Hema |
|---|---|---|
| Opção salva e Painel nesse analito | PARA | PARA |
| Opção salva e Painel em outro analito | OK | OK |
| Sem a opção, fonte FAB sem número | PARA | PARA |
| Sem mudar nada, Painel em RDW-CV | não se aplica | PARA |

- **Efeito:** o gate da próxima entrega para; nada é salvo e a produção fica intacta. Não afeta o uso diário.
- **Contorno:** salvar o arquivo com o Painel em um analito com ETp.
- **Importante:** o defeito está igual na árvore de trabalho da entrega 51.
- **Teste proposto:** BK-33 (caso I02 do qa_adr104), com o Painel salvo no analito da opção e o 078 incluído.

### T50-2 (P2, tela): o topo do Painel usa ETp antigo depois de mudar a ESPQ FONTE

- **Ao escolher a opção:** F7:F9 (ETp %) continuam com o número antigo (WBC 7,00; Proteína total 10,00), com I7 = "-".
- **Ao voltar à fonte**, se o motor leu as especificações com a opção ativa: F7, I7 e O4 = "-", J7 vazio e **nenhuma regra
  iluminada**, com o Sigma certo na Estatística (WBC 2,50). Trocar de analito e voltar não corrige.
- **Reprodução simples (Bio):** abrir, escolher a opção no analito do Painel, trocar de analito e voltar, devolver a fonte.
- **Corrige:** o recálculo completo (`AtualizarEstatistica`, o mesmo `InvalidarCache` do ATUALIZAR DADOS); PASS nos dois.
- **Causa:** `mAnal`, cópia das especificações em `mEstatistica`, só é limpa por `InvalidarCache`. `InvalidarParametros` não a
  limpa, e `Especificacoes.cls` não trata a coluna S.
- **Já existia:** no original (49), CLIA → FAB sem número → CLIA dá o mesmo nos dois produtos; CLIA → VB na Hema também deixa
  F7 antigo. Contraria a frase "Voltar à fonte anterior devolve tudo" (ADR-104 §3).
- **Contorno:** ATUALIZAR DADOS depois de mudar a fonte.
- **Teste proposto:** qa_adr104, caso novo E06: F7:F9 e I7:I9 na ida e na volta, com troca de analito no meio.

### T50-3 (P3, teórico): ruído de ponto flutuante em 4 e 5

De 1 a 4 ulp acima de 4 ou 5 (medidos 1, 2, 4 e 8), o VBA diz Bom/Excelente e a Cfg B2 fica na faixa de baixo: o Excel
compara com 15 dígitos. O efeito é iluminar uma regra a mais. Em ±1e-6 está certo. Não corrigir agora.

## Não executado

- `instalar_modo_historico` (MODO_FONTE / DB_SEAC) e ATUALIZAR DADOS real: exigem o DB_SEAC. O ATUALIZAR foi representado por
  `AtualizarEstatistica`.
- Cadeia completa na Bioquímica: passa de 30 min; feita a curta, mais o 078 à parte. Os outros passos não rodaram na Bio
  com a opção salva.
- Hematologia de uma vez só, sem pular o 078: impossível enquanto o T50-1 existir.
- Opção salva em mais de um analito na reinstalação; exportação do BI com a opção ativa; qualquer outra suíte do gate.
- Aparência na tela (nenhuma imagem foi gerada).
