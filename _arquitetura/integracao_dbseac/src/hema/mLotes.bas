Attribute VB_Name = "mLotes"
Option Explicit
' CAMADA: Lotes
'
' ============================================================================
'  ETAPA 1 -- MULTI-LOTE (ADR-049)
'
'  TRES PAPEIS DE LOTE, TRES NOMES. Tratar dois deles como um so foi a origem
'  dos defeitos que esta versao fecha.
'
'    loteAtivo  (Configuracao!C20) .. lote EM USO. Decide so o lote do
'                                    resultado NOVO (Importar, frmCorrida) e
'                                    as views operacionais Registros/Liberacao.
'    loteSel    (Painel!H3) ......... lote EM ANALISE, escolhido no Painel.
'                                    Chave de tudo que INTERPRETA: Calc,
'                                    grafico, motor, Eventos_Westgard,
'                                    Estatistica. O nome loteAnalise e o
'                                    loteSel efetivo (vazio -> loteAtivo).
'    loteParam  (Configuracao!G2) ... lote cujos parametros estao na tela
'                                    Analitos!E:J (o editor). Segue o loteSel.
'
'  Escolher um lote antigo para ANALISE nao pode mudar o lote em que o proximo
'  resultado sera gravado. Por isso loteSel nao e loteAtivo.
'
'  FONTE UNICA DOS PARAMETROS: LotesStore, uma linha por (lote, analito),
'  achada pela CHAVE da coluna P ("LOTE|ANALITO"). Nunca pela posicao do lote
'  no cadastro, nunca pela ordem dos analitos. Motor, Estatistica, BI e as
'  formulas do Calc leem todos por esta chave.
'
'  LOTE SEM PARAMETRO NAO HERDA. A versao anterior copiava a media/DP do lote
'  que estava na tela para o lote novo "para nao redigitar 40 analitos". Media
'  e DP sao propriedades do MATERIAL: herdadas, viram um grafico plausivel com
'  limites de outro lote. Agora o lote novo nasce vazio, e quem pergunta por
'  ele recebe False e nao interpreta.
' ============================================================================
Private Const CAP_ANALITOS As Long = 40
Private Const NLB_LIBER As Long = 200
Private Const LIB_AVISO As String = "L2"     ' ADR-113: o aviso da lista de corridas (era H2) -- C:J sao as assinaturas
Private Const LS_ABA As String = "LotesStore"
Private Const LS_R0 As Long = 2
Private Const LS_CAPLINHAS As Long = 4000     ' 100 lotes x 40 analitos (nomes ls*)
Private Const LS_C_LOTE As Long = 1           ' A
Private Const LS_C_IDX As Long = 2            ' B  posicao do analito (legado, informativo)
Private Const LS_C_MED1 As Long = 3           ' C..H = Med/DP N1, N2, N3
Private Const LS_C_NOME As Long = 15          ' O  analito
Private Const LS_C_CHAVE As Long = 16         ' P  LOTE|ANALITO
Private Const AN_ABA As String = "Analitos"          ' antes do ADR-074; depois, "Especificações" (AbaEspec)
Private Const ESP_ABA As String = "Especificações"   ' ADR-074: o motor (catalogo, biblioteca anual, lote em analise)
Private Const AN_R0 As Long = 4
Private Const AN_C_MED1 As Long = 5           ' Analitos!E

' TrocarLote -> TrocarLoteAnalise: a chamada interna entra na operacao que ja esta aberta
Private mDentroTrocaLote As Boolean
Private mLS As Variant                        ' snapshot LotesStore A..P
Private mLSIdx As Object                      ' chave -> linha do snapshot
Private mLSok As Boolean
' ADR-073: retrato da especificacao em cada linha gravada da LotesStore (Q..W)
Private Const LS_C_FONTE As Long = 17         ' Q  fonte da especificacao (CLIA / VB / FAB / Config)
Private Const LS_C_ANO As Long = 18           ' R  ano da referencia (Analitos "ESPECIFICACOES DO ANO")
Private Const LS_C_ETP As Long = 19           ' S  ETp % vigente ao gravar
Private Const LS_C_CVTP As Long = 20          ' T  CVTp % vigente ao gravar
Private Const LS_C_QUANDO As Long = 21        ' U  registrado em
Private Const LS_C_QUEM As Long = 22          ' V  usuario
Private Const LS_C_ORIGEM As Long = 23        ' W  digitado / CIQ (20 primeiros)
Private Const LS_C_TESTE1 As Long = 24       ' X..Z TESTE_N1..N3 (ADR-078): bit 1 = Media de TESTE (ADR-076), bit 2 = DP
Private Const LS_C_ULT As Long = 26
Private Const ENG_ABA As String = "Eng_Saida"
Private Const ENG_AVISO As String = "Y1"        ' ADR-078: aviso do ajuste do filtro (nome engAviso)
Private Const ENG_FILTRO As String = "AA1"      ' ADR-078: filtro da rotina guardado (nome engFiltroRotina)
Private Const N_CIQ_ALVO As Long = 20         ' CLSI C24: media/DP de um lote novo com >= 20 resultados
Private Const FATOR_DP_TESTE As Double = 1.5  ' ADR-076: DP de TESTE = 1,5 x o do lote em uso (pedido do usuario)

' ---- cadastro de lotes (Configuracao) -- ADR-060 ----
' Linha do lote = POSICAO no cadastro: BlocoDoLote/BlocoDoLoteBI enderecam por ela
' os blocos de LiberStore/RegistrosStore. Lote novo e sempre ANEXADO depois da
' ultima linha usada -- reaproveitar um buraco herdaria as assinaturas de outro lote.
Private Const LCAD_ABA As String = "Configuração"
Private Const LCAD_R0 As Long = 26
Private Const LCAD_R1 As Long = 125
Private Const LCAD_C_LOTE As Long = 3          ' C  codigo (regLoteCol)
Private Const LCAD_C_VAL As Long = 4           ' D  validade (regValidadeCol)
Private Const LCAD_C_ORIG As Long = 5          ' E  origem do cadastro (texto para o usuario)
Private Const LCAD_C_SOMBRA As Long = 30       ' AD validade registrada (oculta) -- o "antes" da trilha
Private Const LCAD_C_NAOMON As Long = 7        ' G  "QC não monitorado por esse sistema" (X) -- ADR-114
Private Const LCAD_C_NMSOMBRA As Long = 31     ' AE marca registrada (oculta) -- o "antes" da trilha da coluna G

' ============================ CHAVE E LOTE EM ANALISE ============================
Public Function ChaveLote(ByVal lote As String, ByVal analito As String) As String
    ChaveLote = UCase$(Trim$(lote)) & "|" & UCase$(Trim$(analito))
End Function

' Lote em analise no Painel. Vazio cai no lote em uso -- a mesma regra do nome
' loteAnalise, para formula e VBA nunca discordarem.
' ADR-086: Painel H3 vazio = TODOS os lotes no grafico (motor: cada ponto com o alvo do seu lote; Westgard lote a lote).
' Edicao de Media/DP, LotesStore, eventos oficiais e estatistica por lote continuam no lote em uso (LotePainel).
Public Function TodosOsLotes() As Boolean
    On Error Resume Next
    TodosOsLotes = (Len(Trim$(CStr(ThisWorkbook.Names("loteSel").RefersToRange.Value))) = 0)
End Function

Public Function LotePainel() As String
    Dim s As String
    On Error Resume Next
    s = Trim$(CStr(ThisWorkbook.Names("loteSel").RefersToRange.Value))
    On Error GoTo 0
    If s = "" Then s = LoteAtivoCore()
    LotePainel = LoteCanonico(s)
End Function

' Codigo do lote COMO CADASTRADO. Numa celula que nao e texto, o Excel faz de
' "010" o numero 10 -- e o nucleo gravado no banco continua "010". Casar pelo
' texto e, na falta, pelo valor devolve o codigo verdadeiro.
Public Function LoteCanonico(ByVal v As Variant) As String
    Dim s As String, rng As Range, t As String, cand As String, vals As Variant, i As Long
    s = Trim$(CStr(v))
    LoteCanonico = s
    If s = "" Then Exit Function
    On Error Resume Next
    Set rng = ThisWorkbook.Names("regLoteCol").RefersToRange
    On Error GoTo 0
    If rng Is Nothing Then Exit Function
    ' ADR-062: UMA leitura em bloco (era celula a celula por COM, ~6 vezes por clique)
    vals = rng.Value
    For i = 1 To UBound(vals, 1)
        t = Trim$(CStr(vals(i, 1)))
        If t <> "" Then
            If t = s Then LoteCanonico = t: Exit Function
            If cand = "" And IsNumeric(s) And IsNumeric(t) Then
                If CDbl(s) = CDbl(t) Then cand = t
            End If
        End If
    Next i
    If cand <> "" Then LoteCanonico = cand
End Function

' Grava o lote no seletor do Painel como TEXTO (o apostrofo impede o Excel de
' converter "010" em 10). O formato da celula acrescenta "Lote " na tela.
Private Sub GravarLoteSel(ByVal lote As String)
    ThisWorkbook.Names("loteSel").RefersToRange.Value = "'" & lote
End Sub

Private Function LoteParamTela() As String
    On Error Resume Next
    LoteParamTela = Trim$(CStr(ThisWorkbook.Names("loteParam").RefersToRange.Value))
End Function

' Lote cujos Media/DP estao na tela do motor (loteParam). Publico para a aba de blocos (ADR-074).
Public Function LoteEmTela() As String
    LoteEmTela = LoteParamTela()
End Function

' ADR-074: a aba do MOTOR (catalogo, biblioteca anual de especificacoes, lote em analise) chama
' "Especificações" depois da migracao; a aba "Analitos" passou a ser a dos blocos por lote.
' Antes da migracao (ou na Hematologia ainda nao migrada) o motor continua sendo a "Analitos".
Public Function AbaEspec() As String
    Dim ws As Object
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ESP_ABA)
    On Error GoTo 0
    If ws Is Nothing Then AbaEspec = AN_ABA Else AbaEspec = ESP_ABA
End Function

' ============================ LEITURA (fonte unica) ============================
Public Sub InvalidarLotes()
    mLSok = False
    mLS = Empty
    Set mLSIdx = Nothing
End Sub

Private Sub GarantirLotes()
    Dim ws As Worksheet, ult As Long, i As Long, k As String
    If mLSok Then Exit Sub
    Set ws = ThisWorkbook.Sheets(LS_ABA)
    Set mLSIdx = CreateObject("Scripting.Dictionary")
    mLSIdx.CompareMode = 1
    ult = ws.Cells(ws.rows.Count, LS_C_CHAVE).End(xlUp).Row
    If ult >= LS_R0 Then
        ' +1 linha: com uma so linha o .Value viria escalar, nao matriz
        mLS = ws.Range(ws.Cells(LS_R0, 1), ws.Cells(ult + 1, LS_C_ULT)).Value     ' ADR-073: + retrato da espec.
        For i = 1 To UBound(mLS, 1)
            k = UCase$(Trim$(CStr(mLS(i, LS_C_CHAVE))))
            If k <> "" Then
                ' duplicata nao sobrescreve: vale a primeira, e ConferirLotesStore acusa
                If Not mLSIdx.Exists(k) Then mLSIdx.Add k, i
            End If
        Next i
    Else
        mLS = Empty
    End If
    mLSok = True
End Sub

Private Function NumeroValido(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbString, vbBoolean: Exit Function   ' "5" digitado como texto nao e parametro
    End Select
    NumeroValido = IsNumeric(v)
End Function

' Media e DP de UM lote para (analito, nivel). False = nao ha parametro
' utilizavel (ausente, texto, DP <= 0): quem recebe False NAO interpreta.
Public Function ParametrosLote(ByVal lote As String, ByVal analito As String, _
                               ByVal nivel As Long, ByRef media As Double, _
                               ByRef dp As Double) As Boolean
    Dim k As String, r As Long, c As Long, vM As Variant, vD As Variant
    media = 0: dp = 0
    If Trim$(lote) = "" Or Trim$(analito) = "" Then Exit Function
    If nivel < 1 Or nivel > 3 Then Exit Function
    GarantirLotes
    k = ChaveLote(lote, analito)
    If Not mLSIdx.Exists(k) Then Exit Function
    r = mLSIdx(k)
    c = LS_C_MED1 + (nivel - 1) * 2
    vM = mLS(r, c): vD = mLS(r, c + 1)
    If Not NumeroValido(vM) Or Not NumeroValido(vD) Then Exit Function
    If CDbl(vD) <= 0 Then Exit Function
    media = CDbl(vM): dp = CDbl(vD)
    ParametrosLote = True
End Function

' Atalhos para teste e planilha: devolvem "" quando nao ha parametro valido.
Public Function MediaDoLote(ByVal lote As String, ByVal analito As String, ByVal nivel As Long) As Variant
    Dim m As Double, s As Double
    If ParametrosLote(lote, analito, nivel, m, s) Then MediaDoLote = m Else MediaDoLote = ""
End Function

Public Function DPDoLote(ByVal lote As String, ByVal analito As String, ByVal nivel As Long) As Variant
    Dim m As Double, s As Double
    If ParametrosLote(lote, analito, nivel, m, s) Then DPDoLote = s Else DPDoLote = ""
End Function

' ============================ ESCRITA NA STORE ============================
' Indice chave -> linha da PLANILHA, e a ultima linha usada (pela coluna A).
Private Function IndiceStore(ByVal ws As Worksheet, ByRef ult As Long) As Object
    Dim d As Object, v As Variant, i As Long, k As String, ultP As Long
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    ult = ws.Cells(ws.rows.Count, LS_C_LOTE).End(xlUp).Row
    ultP = ws.Cells(ws.rows.Count, LS_C_CHAVE).End(xlUp).Row
    If ultP > ult Then ult = ultP
    If ult < LS_R0 Then ult = LS_R0 - 1
    If ult >= LS_R0 Then
        v = ws.Range(ws.Cells(LS_R0, LS_C_CHAVE), ws.Cells(ult + 1, LS_C_CHAVE)).Value
        For i = 1 To UBound(v, 1)
            k = UCase$(Trim$(CStr(v(i, 1))))
            If k <> "" Then If Not d.Exists(k) Then d.Add k, LS_R0 + i - 1
        Next i
    End If
    Set IndiceStore = d
End Function

' ADR-074: grava UM valor (j = 1..6: Media N1, DP N1, Media N2, DP N2, Media N3, DP N3) do lote x analito
' direto na LotesStore, pela chave -- o caminho dos blocos da aba Analitos e do preenchimento pelo CIQ.
' Cria a linha so quando ha valor. esp = Array(fonte, anos, ETp, CVTp): o retrato da especificacao do
' lote, gravado com quem/quando/origem quando o valor muda. Devolve o valor ANTERIOR (Empty se nao havia).
Public Function GravarParametroStore(ByVal lote As String, ByVal analito As String, ByVal j As Long, _
                                     ByVal valor As Variant, ByVal esp As Variant, ByVal origem As String) As Variant
    Dim ws As Worksheet, idx As Object, ult As Long, k As String, r As Long, prot As Boolean, antes As Variant
    Dim nE As Long, sE As String, bitT As Long
    lote = Trim$(lote): analito = Trim$(analito)
    GravarParametroStore = Empty
    If lote = "" Or analito = "" Or j < 1 Or j > 6 Then Exit Function
    If Len(Trim$(CStr(valor))) = 0 Then valor = Empty
    Set ws = ThisWorkbook.Sheets(LS_ABA)
    Set idx = IndiceStore(ws, ult)
    k = ChaveLote(lote, analito)
    If idx.Exists(k) Then r = idx(k)
    If r = 0 Then
        If IsEmpty(valor) Then Exit Function                    ' apagar o que nao existe: nada a fazer
        r = ult + 1
        If r > LS_R0 + LS_CAPLINHAS - 1 Then
            Err.Raise vbObjectError + 491, "mLotes.GravarParametroStore", _
                "LotesStore cheia (" & LS_CAPLINHAS & " linhas). Ampliar LS_CAPLINHAS e os nomes ls*."
        End If
    Else
        antes = ws.Cells(r, LS_C_MED1 + j - 1).Value
        If IsError(antes) Then antes = Empty
    End If
    GravarParametroStore = antes
    On Error GoTo restaura
    prot = LiberarEscrita(ws)
    ws.Cells(r, LS_C_LOTE).NumberFormat = "@"               ' "010" fica "010"
    ws.Cells(r, LS_C_LOTE).Value = lote
    ws.Cells(r, LS_C_IDX).Value = IndiceAnalito(analito)
    ws.Cells(r, LS_C_NOME).Value = analito
    ws.Cells(r, LS_C_CHAVE).Value = k
    ws.Cells(r, LS_C_MED1 + j - 1).Value = valor
    If CStr(antes) <> CStr(valor) Then
        If IsArray(esp) Then
            ws.Cells(r, LS_C_FONTE).Value = esp(0)
            ws.Cells(r, LS_C_ANO).Value = esp(1)
            ws.Cells(r, LS_C_ETP).Value = esp(2)
            ws.Cells(r, LS_C_CVTP).Value = esp(3)
        End If
        ws.Cells(r, LS_C_QUANDO).Value = Now
        ws.Cells(r, LS_C_QUEM).Value = mAuditoria.UsuarioSistema()
        ws.Cells(r, LS_C_ORIGEM).Value = origem
        GarantirCabecalhoTeste ws
        ' ADR-078: o campo digitado deixa de ser TESTE (bit 1 = Media, bit 2 = DP); o nivel sai da marca quando
        ' os dois foram trocados
        bitT = Val(CStr(ws.Cells(r, LS_C_TESTE1 + (j - 1) \ 2).Value)) And Not IIf((j Mod 2) = 1, 1, 2)
        If bitT > 0 Then
            ws.Cells(r, LS_C_TESTE1 + (j - 1) \ 2).Value = bitT
        Else
            ws.Cells(r, LS_C_TESTE1 + (j - 1) \ 2).ClearContents
        End If
    End If
restaura:
    nE = Err.Number: sE = Err.Description
    RestaurarProtecao ws, prot
    InvalidarLotes
    If nE <> 0 Then Err.Raise nE, "mLotes.GravarParametroStore", sE
End Function

' ADR-109: o lote esta no cadastro de lotes (regLoteCol)?
Public Function LoteCadastrado(ByVal lote As String) As Boolean
    Dim c As Range
    lote = Trim$(lote)
    If lote = "" Then Exit Function
    On Error Resume Next
    For Each c In ThisWorkbook.Names("regLoteCol").RefersToRange.Cells
        If StrComp(Trim$(Replace(CStr(c.Value), ".0", "")), lote, vbTextCompare) = 0 Then LoteCadastrado = True: Exit Function
    Next c
End Function

' ADR-109: a linha so e criada para lote cadastrado E analito do catalogo (aba Especificacoes)
Public Function PodeCriarLinhaStore(ByVal lote As String, ByVal analito As String) As Boolean
    If Len(Trim$(analito)) = 0 Then Exit Function
    PodeCriarLinhaStore = LoteCadastrado(lote) And IndiceAnalito(Trim$(analito)) > 0
End Function

' ADR-109 (10/12/2026): lote CADASTRADO (regLoteCol) sem linha na LotesStore para o analito -> cria a linha vazia
' (lote, posicao, nome, chave), para os alvos do laboratorio (mAlvosRef) poderem gravar. Nao grava Media/DP.
' Devolve a linha (0 = lote nao cadastrado / analito vazio).
Public Function GarantirLinhaStore(ByVal lote As String, ByVal analito As String) As Long
    Dim ws As Worksheet, idx As Object, ult As Long, k As String, r As Long, prot As Boolean, nE As Long, sE As String
    lote = Trim$(lote): analito = Trim$(analito)
    If lote = "" Or analito = "" Then Exit Function
    If Not PodeCriarLinhaStore(lote, analito) Then Exit Function
    Set ws = ThisWorkbook.Sheets(LS_ABA)
    Set idx = IndiceStore(ws, ult)
    k = ChaveLote(lote, analito)
    If idx.Exists(k) Then GarantirLinhaStore = idx(k): Exit Function
    r = ult + 1
    If r > LS_R0 + LS_CAPLINHAS - 1 Then
        Err.Raise vbObjectError + 491, "mLotes.GarantirLinhaStore", _
            "LotesStore cheia (" & LS_CAPLINHAS & " linhas). Ampliar LS_CAPLINHAS e os nomes ls*."
    End If
    On Error GoTo restaura
    prot = LiberarEscrita(ws)
    ws.Cells(r, LS_C_LOTE).NumberFormat = "@"
    ws.Cells(r, LS_C_LOTE).Value = lote
    ws.Cells(r, LS_C_IDX).Value = IndiceAnalito(analito)
    ws.Cells(r, LS_C_NOME).Value = analito
    ws.Cells(r, LS_C_CHAVE).Value = k
    GarantirLinhaStore = r
restaura:
    nE = Err.Number: sE = Err.Description
    RestaurarProtecao ws, prot
    InvalidarLotes
    If nE <> 0 Then Err.Raise nE, "mLotes.GarantirLinhaStore", sE
End Function

' ADR-074: a referencia do lote mudou (ano CLIA/VB no bloco). Atualiza so o retrato (fonte, anos, ETp,
' CVTp) da linha que TEM Media/DP; quem e quando dos valores ficam. A mudanca em si vai para a trilha.
Public Sub AtualizarRetratoStore(ByVal lote As String, ByVal analito As String, ByVal esp As Variant)
    Dim ws As Worksheet, idx As Object, ult As Long, r As Long, j As Long, tem As Boolean, prot As Boolean
    If Not IsArray(esp) Then Exit Sub
    Set ws = ThisWorkbook.Sheets(LS_ABA)
    Set idx = IndiceStore(ws, ult)
    If Not idx.Exists(ChaveLote(lote, analito)) Then Exit Sub
    r = idx(ChaveLote(lote, analito))
    For j = 0 To 5
        If NumeroValido(ws.Cells(r, LS_C_MED1 + j).Value) Then tem = True
    Next j
    If Not tem Then Exit Sub
    On Error Resume Next
    prot = LiberarEscrita(ws)
    ws.Cells(r, LS_C_FONTE).Value = esp(0)
    ws.Cells(r, LS_C_ANO).Value = esp(1)
    ws.Cells(r, LS_C_ETP).Value = esp(2)
    ws.Cells(r, LS_C_CVTP).Value = esp(3)
    RestaurarProtecao ws, prot
    InvalidarLotes
End Sub

' Posicao do analito no catalogo (aba do motor, A4:A43); 0 se nao esta.
Private Function IndiceAnalito(ByVal analito As String) As Long
    Dim v As Variant
    On Error Resume Next
    v = Application.Match(analito, ThisWorkbook.Sheets(AbaEspec()).Range(ThisWorkbook.Sheets(AbaEspec()).Cells(AN_R0, 1), _
                          ThisWorkbook.Sheets(AbaEspec()).Cells(AN_R0 + CAP_ANALITOS - 1, 1)), 0)
    If Not IsError(v) Then IndiceAnalito = CLng(v)
End Function

' Carrega na tela os parametros do lote. Sem parametro, a celula fica VAZIA --
' nunca a do lote anterior.
Public Sub CarregarParametrosView(ByVal lote As String)
    Dim wa As Worksheet, nomes As Variant, outp() As Variant
    Dim i As Long, j As Long, r As Long, nm As String, k As String, prot As Boolean, ev As Boolean
    Dim wc As Worksheet, protC As Boolean
    lote = Trim$(lote)
    Set wa = ThisWorkbook.Sheets(AbaEspec())
    ev = Application.EnableEvents
    GarantirLotes
    nomes = wa.Range(wa.Cells(AN_R0, 1), wa.Cells(AN_R0 + CAP_ANALITOS - 1, 1)).Value
    ReDim outp(1 To CAP_ANALITOS, 1 To 6)
    For i = 1 To CAP_ANALITOS
        nm = Trim$(CStr(nomes(i, 1)))
        If nm <> "" And lote <> "" Then
            k = ChaveLote(lote, nm)
            If mLSIdx.Exists(k) Then
                r = mLSIdx(k)
                For j = 1 To 6
                    If IsError(mLS(r, LS_C_MED1 + j - 1)) Then
                        outp(i, j) = Empty
                    Else
                        outp(i, j) = mLS(r, LS_C_MED1 + j - 1)
                    End If
                Next j
            End If
        End If
    Next i
    On Error GoTo restaura
    ' ADR-078: o lote da tela PRIMEIRO, conferido. Tela de um lote rotulada com outro nao acontece mais.
    ' ADR-089 (OC-0051): a Configuracao e protegida -- sem o UserInterfaceOnly da sessao (automacao, arquivo recem-aberto)
    ' o NumberFormat dava erro 1004 e a troca de lote do Painel (H3) parava calada, com o motor do lote anterior.
    ' So libera e grava quando muda: Unprotect/Protect a cada troca de analito custava ~50 ms (qa_desempenho P02).
    If LoteParamTela() <> lote Or CStr(ThisWorkbook.Names("loteParam").RefersToRange.NumberFormat) <> "@" Then
        Set wc = ThisWorkbook.Names("loteParam").RefersToRange.Worksheet
        protC = LiberarEscritaRapida(wc)
        ThisWorkbook.Names("loteParam").RefersToRange.NumberFormat = "@"
        ThisWorkbook.Names("loteParam").RefersToRange.Value = lote
        RestaurarProtecao wc, protC
        protC = False
    End If
    If LoteParamTela() <> lote Then Err.Raise vbObjectError + 492, "mLotes.CarregarParametrosView", _
        "nao foi possivel registrar o lote " & lote & " como lote em tela (Configuracao, loteParam)"
    prot = LiberarEscrita(wa)
    ' ADR-078: carregar a tela nao e digitar -- com eventos ligados (abertura da pasta) a escrita disparava o
    ' ParametroEditado nas 240 celulas
    Application.EnableEvents = False
    wa.Range(wa.Cells(AN_R0, AN_C_MED1), wa.Cells(AN_R0 + CAP_ANALITOS - 1, AN_C_MED1 + 5)).Value = outp
    EscreverLoteEdicao lote                         ' ADR-073: seletor da aba Analitos acompanha
restaura:
    Dim nE As Long, sE As String
    nE = Err.Number: sE = Err.Description
    Application.EnableEvents = ev
    RestaurarProtecao wa, prot
    If protC Then RestaurarProtecao wc, protC
    If nE <> 0 Then Err.Raise nE, "mLotes.CarregarParametrosView", sE
End Sub

' ============================ TROCA DO LOTE EM ANALISE ============================
' Chamado quando Painel!H3 (loteSel) muda. Carrega a tela do lote novo A PARTIR DA LotesStore e refaz o
' motor: grafico, Westgard e eventos passam a falar do lote novo, e so dele.
' ADR-078: a troca NUNCA grava na LotesStore. Antes ela gravava a tela do motor no lote anterior; com a tela
' desatualizada (Media/DP digitada no bloco com os eventos desligados, por exemplo), trocar de lote apagava o
' que o usuario tinha digitado. Quem grava e so a digitacao (bloco, Especificacoes) e o preenchimento pelo CIQ.
Public Sub TrocarLoteAnalise()
    Dim novo As String, atual As String, eqMudou As Boolean, msgAj As String, dentro As Boolean, msgRede As String
    ' ADR-050: uma operacao so -- tela congelada, calculo manual, um recalculo. Chamada de DENTRO
    ' do TrocarLote, entra na operacao dele: o InicioUsuario zerava o contador e o resto do
    ' TrocarLote rodava com tela, eventos e calculo ligados (auditoria 04/10/2026).
    If mDentroTrocaLote Then
        mApp.Inicio "Carregando o lote " & LotePainel() & "..."
    Else
        mApp.InicioUsuario "Carregando o lote " & LotePainel() & "..."
    End If
    On Error GoTo falha
    novo = LotePainel()
    If TodosOsLotes() Then
        ' ADR-086: H3 apagado = TODOS os lotes. Nada de canonizar (gravaria o lote em uso de volta em H3) nem de ajustar
        ' o filtro ao lote (ADR-077): o periodo escolhido decide o que aparece, de todos os lotes. O filtro da rotina
        ' guardado (ADR-078) fica: voltar ao lote em uso depois do TODOS ainda devolve o periodo da rotina.
        DefinirAvisoPainel ""
        GoTo carregar
    End If
    If Len(novo) > 0 Then GravarLoteSel novo       ' canoniza o que o usuario escolheu
    dentro = mDentroTrocaLote
    If dentro Then
        EsquecerFiltroRotina                         ' troca do lote EM USO (Configuracao): outra rotina
    ElseIf FiltroRotinaGuardado() And StrComp(novo, LoteCanonico(LoteAtivoCore()), vbTextCompare) = 0 Then
        eqMudou = RestaurarFiltroRotina(msgAj)       ' ADR-078: de volta ao lote em uso, o filtro de antes
        If AjustarPainelAoLote(novo, msgRede) Then eqMudou = True      ' e se ele nao mostra nada do lote, ajusta
        If Len(msgRede) > 0 Then msgAj = msgAj & " " & msgRede
    Else
        ' ADR-077: lote sem nenhum ponto no filtro atual -> o Painel acompanha (equipamento, analito, periodo)
        eqMudou = AjustarPainelAoLote(novo, msgAj)
    End If
    DefinirAvisoPainel msgAj                         ' ADR-078: aviso no Painel (H4 e A39), nao na barra de status
carregar:
    atual = LoteParamTela()
    CarregarParametrosView novo                      ' store -> tela, sempre (barato); nunca tela -> store
    InvalidarLotes
    mEstatistica.InvalidarParametros      ' ADR-050: o banco nao mudou; o indice fica
    mEstatistica.RecalcularAnalitoAtual
    ' ADR-088 (OC-0003): a aba Estatistica acompanha o lote novo. Na Hematologia n/Media/DP/CV (C:F) sao gravados pelo VBA
    ' a partir de B4 (= lote em analise): sem isto o B4 mudava e os numeros continuavam os do lote anterior (associacao
    ' errada entre lotes) ate o proximo ATUALIZAR. Na Bioquimica refaz o mesmo bloco do Eng_Saida (engEstat).
    If Not eqMudou Then mEstatistica.AtualizarEstatisticaAba     ' com o equipamento mudado o EquipMudou refaz tudo
    mApp.fim
    If eqMudou Then mEstatistica.EquipMudou                ' ADR-077: a Estatistica e a incerteza do outro equipamento
    Exit Sub
falha:
    Dim s As String
    s = Err.Description
    mApp.fim
    Avisar "Nao foi possivel trocar o lote em analise: " & s, vbExclamation
End Sub

' Workbook_Open: garante que Painel, tela de parametros e motor contam a
' mesma historia antes do primeiro clique.
Public Sub SincronizarLotesAoAbrir()
    On Error Resume Next
    ' ADR-086: H3 vazio ao abrir NAO e mais preenchido com o lote em uso -- vazio = TODOS os lotes (escolha do usuario,
    ' que fica salva com o arquivo)
    If LoteParamTela() <> LotePainel() Then CarregarParametrosView LotePainel()    ' ADR-078: so le a store
    InvalidarLotes
    mLotesBlocos.SincronizarBlocos          ' ADR-074: lote cadastrado sem bloco ganha o seu
    mMaterialLote.SincronizarMaterialCadastro   ' ADR-099: coluna Material = regra MATRIZ que vale
End Sub

' ============================ ADR-105: FILTRO UNICO (Painel = Estatistica) ============================
' A Estatistica edita o MESMO filtro do Painel: valida, grava nos nomes do Painel e chama UM orquestrador (FiltroMudou ou
' TrocarLoteAnalise), que refaz as duas telas. A celula da Estatistica e so espelho (volta a ser formula antes disto).
' campo: LOTE, ANO, PERIODO, DE, ATE. Devolve "OK" ou a mensagem (entrada invalida nao muda nada).
Public Function FiltroPelaEstatistica(ByVal campo As String, ByVal valor As Variant) As String
    Dim s As String, msg As String, cad As Variant, ev As Boolean, d As Double, o As Double, alvo As String, outro As String
    If mApp.Ocupado() Then FiltroPelaEstatistica = "Operação em andamento. O filtro não foi alterado.": Exit Function
    If IsError(valor) Then FiltroPelaEstatistica = "Valor inválido. O filtro não foi alterado.": Exit Function
    ev = Application.EnableEvents
    On Error GoTo falha
    s = Trim$(CStr(valor))
    Select Case UCase$(campo)
    Case "LOTE"
        cad = ThisWorkbook.Names("regLoteCol").RefersToRange.Value
        If Len(s) = 0 Then
            msg = "A Estatística é sempre de um lote. Para ver todos os lotes no gráfico, apague o Lote no Painel (H3)."
        ElseIf Not LoteNoCadastro(s, cad) Then
            msg = "O lote " & s & " não está no cadastro de lotes (Configuração). O filtro não foi alterado."
        Else
            Application.EnableEvents = False
            GravarLoteSel LoteCanonico(s)
            Application.EnableEvents = ev
            TrocarLoteAnalise
        End If
    Case "ANO"
        If Not IsNumeric(valor) Or Len(s) = 0 Then
            msg = "Escolha o Ano na lista. Para tirar o filtro, escolha Tudo (sem filtro) em Período."
        ElseIf CDbl(valor) < 1900 Or CDbl(valor) > 2200 Or CDbl(valor) <> Int(CDbl(valor)) Then
            msg = "Ano inválido. O filtro não foi alterado."
        Else
            EsquecerFiltroRotina
            Application.EnableEvents = False
            ThisWorkbook.Names("filtroAno").RefersToRange.Value = CLng(valor)
            mApp.AnoEscolhido
            mApp.AplicarFiltroAnoMes
            Application.EnableEvents = ev
            mEstatistica.FiltroMudou
        End If
    Case "PERIODO"
        If Len(s) = 0 Then s = "Tudo (sem filtro)"
        If Not PeriodoDaLista(s) Then
            msg = "Escolha o Período na lista. O filtro não foi alterado."
        Else
            EsquecerFiltroRotina
            Application.EnableEvents = False
            ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value = s
            mApp.AplicarFiltroAnoMes
            Application.EnableEvents = ev
            mEstatistica.FiltroMudou
        End If
    Case "DE", "ATE"
        alvo = IIf(UCase$(campo) = "DE", "filtroDe", "filtroAte")
        outro = IIf(UCase$(campo) = "DE", "filtroAte", "filtroDe")
        If Len(s) > 0 Then
            If IsDate(valor) Then d = Int(CDbl(CDate(valor)))
            If d < 36526 Or d > 73050 Then msg = "Digite uma data válida, por exemplo 01/11/2026. O filtro não foi alterado."
            If IsDate(ThisWorkbook.Names(outro).RefersToRange.Value) Then o = Int(CDbl(ThisWorkbook.Names(outro).RefersToRange.Value2))
            If Len(msg) = 0 And o > 0 Then
                If (alvo = "filtroDe" And d > o) Or (alvo = "filtroAte" And d < o) Then _
                    msg = "A data De não pode ser maior que a data Até. O filtro não foi alterado. Mude antes a outra data (" & _
                          Format$(o, "dd/mm/yyyy") & ")."
            End If
        End If
        If Len(msg) = 0 Then
            EsquecerFiltroRotina
            Application.EnableEvents = False
            If Len(s) = 0 Then
                ThisWorkbook.Names(alvo).RefersToRange.ClearContents
            Else
                ThisWorkbook.Names(alvo).RefersToRange.Value = CDate(d)
            End If
            mApp.PeriodoPersonalizado
            Application.EnableEvents = ev
            mEstatistica.FiltroMudou
        End If
    Case Else
        msg = "Campo desconhecido: " & campo
    End Select
    If Len(msg) = 0 Then msg = "OK"
    FiltroPelaEstatistica = msg
    Exit Function
falha:
    msg = "Não foi possível aplicar o filtro: " & Err.Description
    Application.EnableEvents = ev
    FiltroPelaEstatistica = msg
End Function

' O rotulo esta na lista do Periodo do Painel (K4)? Texto fora dela viraria "Ano inteiro" em mPeriodo.VisaoDoRotulo.
Private Function PeriodoDaLista(ByVal s As String) As Boolean
    Dim v As Variant, x As Variant
    v = Split(Replace(CStr(ThisWorkbook.Names("filtroPeriodo").RefersToRange.Validation.Formula1), ";", ","), ",")
    For Each x In v
        If StrComp(Trim$(CStr(x)), s, vbTextCompare) = 0 Then PeriodoDaLista = True: Exit Function
    Next x
End Function

' ============================ EDICAO DE PARAMETRO ============================
' Worksheet_Change da aba Analitos, zona E4:J43. Grava NA HORA na linha do
' lote em tela e deixa rastro de quem mudou o que (ISO 15189 8.4).
Public Sub ParametroEditado(ByVal Target As Range)
    Dim wa As Worksheet, zona As Range, c As Range, lote As String
    Dim an As String, nv As Long, campo As String, antes As Object, a As Variant
    Dim ev As Boolean, invalidos As String
    Set wa = ThisWorkbook.Sheets(AbaEspec())
    Set zona = Intersect(Target, wa.Range("E4:J43"))
    If zona Is Nothing Then Exit Sub
    lote = LoteParamTela()
    If lote = "" Then
        Avisar "Nenhum lote em edicao. Escolha o lote ao lado do titulo da aba Analitos (ou no Painel, H3).", vbExclamation
        Exit Sub
    End If

    mApp.InicioUsuario "Gravando parametros do lote " & lote & "..."
    On Error GoTo falha

    ' "antes" vem da STORE (o que valia), nao da tela (que ja mudou)
    Set antes = CreateObject("Scripting.Dictionary")
    For Each c In zona.Cells
        an = Trim$(CStr(wa.Cells(c.Row, 1).Value))
        If an <> "" Then antes(c.Address) = ValorNaStore(lote, an, c.Column - AN_C_MED1 + 1)
    Next c

    ' ADR-078: celula a celula, pela mesma rotina dos blocos (antes gravava a tela inteira do motor)
    For Each c In zona.Cells
        an = Trim$(CStr(wa.Cells(c.Row, 1).Value))
        If an <> "" Then GravarParametroStore lote, an, c.Column - AN_C_MED1 + 1, c.Value, _
                                              EspecDaLinha(wa, c.Row), "digitado na aba Especificações"
    Next c
    InvalidarLotes

    For Each c In zona.Cells
        an = Trim$(CStr(wa.Cells(c.Row, 1).Value))
        If an <> "" Then
            nv = (c.Column - AN_C_MED1) \ 2 + 1
            If ((c.Column - AN_C_MED1) Mod 2) = 0 Then campo = "Media" Else campo = "DP"
            a = antes(c.Address)
            If CStr(a) <> CStr(c.Value) Then
                mAuditoria.Auditar mAuditoria.CAT_CONFIG, "PARAMETRO_LOTE_ALTERADO", "mLotes", _
                    0, Empty, "", lote, nv, an, a, c.Value, "", "", _
                    campo & " N" & nv, "Parametro " & campo & " N" & nv & " do lote " & lote & _
                    " alterado na aba Analitos."
            End If
            If Len(Trim$(CStr(c.Value))) > 0 Then
                If Not NumeroValido(c.Value) Then
                    invalidos = invalidos & vbCrLf & "  " & an & " " & campo & " N" & nv & ": nao numerico"
                ElseIf campo = "DP" And CDbl(c.Value) <= 0 Then
                    invalidos = invalidos & vbCrLf & "  " & an & " DP N" & nv & ": precisa ser maior que zero"
                End If
            End If
        End If
    Next c

    mEstatistica.InvalidarParametros      ' ADR-050: parametro mudou, banco nao
    mEstatistica.RecalcularAnalitoAtual
    AtualizarResumoLote                   ' ADR-073
    mLotesBlocos.EscreverValoresDoLote lote          ' ADR-076: o bloco do lote mostra o que foi gravado
    mApp.fim
    If Len(invalidos) > 0 Then
        Avisar "Parametro gravado, mas NAO sera usado ate ser corrigido " & _
               "(o lote fica sem media/DP e o Westgard nao e avaliado):" & invalidos, vbExclamation
    End If
    Exit Sub
falha:
    Dim s As String
    s = Err.Description
    mApp.fim
    Avisar "Falha ao gravar parametro do lote " & lote & ": " & s, vbCritical
End Sub

' ADR-076: os 40 x 6 valores (Media/DP N1..N3) do lote, na ordem do catalogo (nomes: 40 x 1). O bloco do lote
' na aba Analitos mostra ESTES valores, como VALOR (sem formula); vazio onde a store nao tem.
Public Function ValoresDoLote(ByVal lote As String, ByVal nomes As Variant) As Variant
    Dim outp() As Variant, i As Long, j As Long, k As String, r As Long, nm As String
    ReDim outp(1 To CAP_ANALITOS, 1 To 6)
    GarantirLotes
    lote = Trim$(lote)
    For i = 1 To CAP_ANALITOS
        nm = Trim$(CStr(nomes(i, 1)))
        If nm <> "" And lote <> "" Then
            k = ChaveLote(lote, nm)
            If mLSIdx.Exists(k) Then
                r = mLSIdx(k)
                For j = 1 To 6
                    If Not IsError(mLS(r, LS_C_MED1 + j - 1)) Then outp(i, j) = mLS(r, LS_C_MED1 + j - 1)
                Next j
            End If
        End If
    Next i
    ValoresDoLote = outp
End Function

' Valor gravado (j = 1..6) do lote x analito; Empty se nao ha.
Public Function ValorDoLote(ByVal lote As String, ByVal analito As String, ByVal j As Long) As Variant
    ValorDoLote = ValorNaStore(lote, analito, j)
End Function

Private Function ValorNaStore(ByVal lote As String, ByVal analito As String, ByVal j As Long) As Variant
    Dim k As String
    GarantirLotes
    k = ChaveLote(lote, analito)
    ValorNaStore = Empty
    If mLSIdx.Exists(k) Then
        If Not IsError(mLS(mLSIdx(k), LS_C_MED1 + j - 1)) Then ValorNaStore = mLS(mLSIdx(k), LS_C_MED1 + j - 1)
    End If
End Function

' MsgBox so com gente olhando: sob automacao (Interactive = False) um modal
' invisivel trava o Excel inteiro.
Private Sub Avisar(ByVal msg As String, ByVal estilo As VbMsgBoxStyle)
    If Application.Interactive Then MsgBox msg, estilo, "Lotes"
End Sub

' ============================ CONFERENCIA ============================
' Integridade da store: chave duplicada, chave que nao bate com lote+nome,
' linha com valor e sem chave. Devolve "ok" ou a lista de problemas.
Public Function ConferirLotesStore() As String
    Dim ws As Worksheet, ult As Long, v As Variant, i As Long, d As Object
    Dim k As String, esperado As String, prob As String, n As Long
    Set ws = ThisWorkbook.Sheets(LS_ABA)
    ult = ws.Cells(ws.rows.Count, LS_C_LOTE).End(xlUp).Row
    If ult < LS_R0 Then ConferirLotesStore = "ok|0": Exit Function
    v = ws.Range(ws.Cells(LS_R0, 1), ws.Cells(ult + 1, LS_C_CHAVE)).Value
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    For i = 1 To UBound(v, 1) - 1
        k = UCase$(Trim$(CStr(v(i, LS_C_CHAVE))))
        If k <> "" Then
            n = n + 1
            esperado = ChaveLote(CStr(v(i, LS_C_LOTE)), CStr(v(i, LS_C_NOME)))
            If k <> esperado Then prob = prob & "; L" & (i + LS_R0 - 1) & " chave " & k & " <> " & esperado
            If d.Exists(k) Then prob = prob & "; duplicada " & k Else d.Add k, i
        ElseIf Len(Trim$(CStr(v(i, LS_C_MED1)) & CStr(v(i, LS_C_MED1 + 1)))) > 0 Then
            prob = prob & "; L" & (i + LS_R0 - 1) & " tem media/DP e nao tem chave"
        End If
    Next i
    If Len(prob) = 0 Then ConferirLotesStore = "ok|" & n Else ConferirLotesStore = "ERRO|" & n & prob
End Function

' ============================ LOTE EM USO (Configuracao) ============================
Private Function BlocoDoLote(ByVal lote As String) As Long
    ' posicao (1-based) do lote no registro; 0 se nao encontrado.
    ' So para as views OPERACIONAIS (Liberacao, Registros). Parametro nao usa bloco.
    Dim rng As Range, c As Range, k As Long
    BlocoDoLote = 0
    If Trim$(lote) = "" Then Exit Function
    On Error Resume Next
    Set rng = ThisWorkbook.Names("regLoteCol").RefersToRange
    If rng Is Nothing Then Exit Function
    k = 0
    For Each c In rng
        k = k + 1
        If Trim$(CStr(c.Value)) = Trim$(lote) Then
            BlocoDoLote = k
            Exit Function
        End If
    Next c
End Function

Private Sub SalvarViewNoBloco(ByVal iBloco As Long)
    ' grava as views operacionais (Liberacao assinaturas, Registros) no bloco do lote.
    If iBloco < 1 Then Exit Sub
    On Error Resume Next
    Dim stL As Worksheet, rb0 As Long, srcL As Range
    Set stL = ThisWorkbook.Sheets("LiberStore")
    rb0 = 2 + (iBloco - 1) * NLB_LIBER
    Set srcL = ThisWorkbook.Names("libView").RefersToRange          ' ADR-113: C4:J203 (200 x 8); antes C4:F203
    ' A-01 (24/11/2026): sem UserInterfaceOnly na sessao (automacao, BeforeSave) a gravacao falhava calada e a troca
    ' de lote apagava as assinaturas -- libera e restaura como pede o ADR-046
    Dim protL As Boolean
    protL = mSeguranca.LiberarEscritaRapida(stL)
    ' ADR-113: a assinatura e imagem dentro da celula (valor = erro): guarda vazio -- a imagem e refeita pelo login (I/J)
    Dim vL As Variant, iL As Long, jL As Long
    vL = srcL.Value
    For iL = 1 To UBound(vL, 1)
        For jL = 1 To UBound(vL, 2)
            If IsError(vL(iL, jL)) Then vL(iL, jL) = ""
        Next jL
    Next iL
    stL.Range(stL.Cells(rb0, 1), stL.Cells(rb0 + NLB_LIBER - 1, srcL.Columns.Count)).Value = vL
    ' 23/11/2026: o RUN de cada linha vai junto (coluna depois da vista), para a assinatura voltar ao lado do MESMO RUN
    stL.Range(stL.Cells(rb0, srcL.Columns.Count + 1), stL.Cells(rb0 + NLB_LIBER - 1, srcL.Columns.Count + 1)).Value = _
        srcL.Worksheet.Range(srcL.Worksheet.Cells(srcL.Row, 1), srcL.Worksheet.Cells(srcL.Row + NLB_LIBER - 1, 1)).Value
    mSeguranca.RestaurarProtecao stL, protL
    ' ADR-087: a aba Registros virou a tabela unica tblRegistros (todos os lotes) -- a RegistrosStore fica como arquivo
    ' historico e nao e mais gravada
    If Not mCalibracao.TabelaRegistros() Is Nothing Then Exit Sub
    Dim wsReg As Worksheet, rr0 As Long, srcR As Range
    Set wsReg = ThisWorkbook.Sheets("RegistrosStore")
    rr0 = 2 + (iBloco - 1) * NLB_LIBER
    ' ADR-084: B4:L203 (200 x 11; K = ID do resultado da calibracao, L = equipamento) -- a largura vem do nome
    Set srcR = ThisWorkbook.Names("regView").RefersToRange          ' B4:J203 (200 x 9) antes do ADR-084
    Dim protR As Boolean
    protR = mSeguranca.LiberarEscritaRapida(wsReg)
    wsReg.Range(wsReg.Cells(rr0, 1), wsReg.Cells(rr0 + NLB_LIBER - 1, srcR.Columns.Count)).Value = srcR.Value
    mSeguranca.RestaurarProtecao wsReg, protR
End Sub

Private Sub CarregarBlocoNaView(ByVal iBloco As Long)
    ' Assinaturas de Liberacao: sempre carrega (limpa se o bloco estiver vazio) -- nunca herda.
    If iBloco < 1 Then Exit Sub
    On Error Resume Next
    Dim stL As Worksheet, rb0 As Long, dstL As Range
    Set stL = ThisWorkbook.Sheets("LiberStore")
    rb0 = 2 + (iBloco - 1) * NLB_LIBER
    Set dstL = ThisWorkbook.Names("libView").RefersToRange
    ' A-01 (24/11/2026): a aba Liberacao pode estar protegida sem UserInterfaceOnly (ADR-046)
    Dim protV As Boolean
    protV = mSeguranca.LiberarEscritaRapida(dstL.Worksheet)
    dstL.Value = stL.Range(stL.Cells(rb0, 1), stL.Cells(rb0 + NLB_LIBER - 1, dstL.Columns.Count)).Value   ' ADR-113
    ' 23/11/2026: os RUNs com que as assinaturas foram gravadas (vazio em bloco antigo = alinhamento por posicao)
    dstL.Worksheet.Range(dstL.Worksheet.Cells(dstL.Row, 1), dstL.Worksheet.Cells(dstL.Row + NLB_LIBER - 1, 1)).Value = _
        stL.Range(stL.Cells(rb0, dstL.Columns.Count + 1), stL.Cells(rb0 + NLB_LIBER - 1, dstL.Columns.Count + 1)).Value
    mSeguranca.RestaurarProtecao dstL.Worksheet, protV
    ' ADR-087: tabela unica -- a vista so passa a filtrar o lote que entrou
    If Not mCalibracao.TabelaRegistros() Is Nothing Then Exit Sub
    Dim wsReg As Worksheet, rr0 As Long, dstR As Range
    Set wsReg = ThisWorkbook.Sheets("RegistrosStore")
    rr0 = 2 + (iBloco - 1) * NLB_LIBER
    Set dstR = ThisWorkbook.Names("regView").RefersToRange
    Dim protRV As Boolean
    protRV = mSeguranca.LiberarEscritaRapida(dstR.Worksheet)
    dstR.Value = wsReg.Range(wsReg.Cells(rr0, 1), wsReg.Cells(rr0 + NLB_LIBER - 1, dstR.Columns.Count)).Value   ' ADR-084
    mSeguranca.RestaurarProtecao dstR.Worksheet, protRV
End Sub

' Chamado pelo Worksheet_Change da Configuracao quando o lote EM USO muda.
' Troca as views operacionais e leva o Painel junto: quem troca o lote de
' trabalho quer ver o lote novo. O caminho inverso (Painel -> lote em uso)
' nao existe de proposito.
Public Sub TrocarLote()
    Dim novo As String, atual As String, iAtual As Long, iNovo As Long, emOp As Boolean
    On Error GoTo fim
    novo = Trim$(CStr(ThisWorkbook.Names("loteAtivo").RefersToRange.Value))
    atual = Trim$(CStr(ThisWorkbook.Names("loteCarregado").RefersToRange.Value))
    If novo = atual Then GoTo fim
    If novo = "" Then GoTo fim
    iNovo = BlocoDoLote(novo)
    If iNovo = 0 Then
        Avisar "O lote '" & novo & "' nao esta no registro (Configuracao). Cadastre-o antes de usar.", vbExclamation
        ThisWorkbook.Names("loteAtivo").RefersToRange.Value = atual
        GoTo fim
    End If
    mApp.InicioUsuario "Trocando o lote em uso para " & novo & "..."
    emOp = True
    iAtual = BlocoDoLote(atual)
    If iAtual > 0 Then SalvarViewNoBloco iAtual           ' persiste o lote que estava em uso
    CarregarBlocoNaView iNovo
    mSeguranca.RedesenharAssinaturas          ' ADR-084: imagens de assinatura do lote que entrou (pelo login de cada linha)
    mCalibracao.FiltrarRegistrosPorLote novo     ' ADR-087: a aba Registros (tabela unica) mostra o lote que entrou;
                                                 ' o filtro redesenha as assinaturas das linhas visiveis (ADR-085)
    ThisWorkbook.Names("loteCarregado").RefersToRange.Value = novo
    SalvarViewNoBloco iNovo
    AtualizarListaLiberacao
    mEstatistica.InvalidarCache           ' Registros (repeticoes/calibracao) mudou de lote
    GravarLoteSel novo
    mDentroTrocaLote = True
    TrocarLoteAnalise
    mDentroTrocaLote = False
    ' ADR-050: Calculate, e nao CalculateFull. O CalculateFull refazia a pasta
    ' INTEIRA (~15 s com cinco anos de banco) para atualizar o que depende do
    ' lote em uso -- e isso o Calculate ja faz, porque so o que mudou fica sujo.
    Application.Calculate
    AtualizarEixos
    HookCharts
fim:
    mDentroTrocaLote = False
    If emOp Then mApp.fim
End Sub

' ============================ LIBERACAO: LISTA DE CORRIDAS ============================
' Liberacao!A:B -- as corridas do lote EM USO, RUN crescente, e a data de cada uma.
'
' ADR-050: eram 600 formulas (AGGREGATE e MINIFS sobre o banco inteiro) que o
' Excel refazia a CADA gravacao no banco -- o grosso dos 25 s de uma
' importacao com cinco anos de dados. A regra e a mesma, numa varredura:
'   A = RUN com ao menos uma linha Ativa do lote em uso (rRunUnico=1, rLote)
'   B = a menor data Ativa desse RUN no lote (MINIFS)
' A ORDEM (RUN crescente) e a das formulas. 23/11/2026: as assinaturas de libView (C:F) acompanham o RUN -- um RUN
' novo no meio da lista (manual num dia passado, automatico atrasado, inativacao) deslocava as assinaturas para o
' RUN vizinho (qa_fluxo_manual F05e). Assinatura cujo RUN saiu da lista nao se perde: vai para o fim, com aviso.
' Chamada por mBanco.AtualizarFlagsBanco (toda gravacao/exclusao no banco),
' por TrocarLote e na instalacao.
' ADR-113: a imagem da assinatura dentro da celula chega como valor de erro em .Value (CStr dele = erro 13). Vira ""
' -- a imagem e refeita pelo login (mSeguranca.RedesenharAssinaturas).
Private Sub SemErro(ByRef v As Variant)
    Dim i As Long, j As Long
    If Not IsArray(v) Then
        If IsError(v) Then v = ""
        Exit Sub
    End If
    For i = LBound(v, 1) To UBound(v, 1)
        For j = LBound(v, 2) To UBound(v, 2)
            If IsError(v(i, j)) Then v(i, j) = ""
        Next j
    Next i
End Sub

Public Sub AtualizarListaLiberacao(Optional ByVal dados As Variant)
    Dim ws As Worksheet, lote As String, i As Long, n As Long, cod As String
    Dim d As Object, r As Long, dt As Variant, k As Variant, runs() As Long
    Dim a As Long, b As Long, tmp As Long, out() As Variant, prot As Boolean, NCL As Long
    On Error GoTo fim
    Set ws = ThisWorkbook.Sheets("Liberação")
    NCL = ThisWorkbook.Names("libView").RefersToRange.Columns.Count     ' ADR-113: 8 (C:J); antes 4 (C:F)
    lote = LoteAtivoCore()
    If IsMissing(dados) Then dados = CarregarDB()
    Dim eqF As String
    eqF = mEstatistica.EquipFiltro()        ' ADR-057: corridas do equipamento em analise
    Set d = CreateObject("Scripting.Dictionary")
    If Not IsEmpty(dados) And Len(lote) > 0 Then
        For i = 1 To UBound(dados, 1)
            If Trim$(CStr(dados(i, COL_STATUS))) = ST_ATIVO And _
               (Len(eqF) = 0 Or UCase$(Trim$(CStr(dados(i, COL_EQUIP)))) = eqF) Then
                If Len(Trim$(CStr(dados(i, COL_RUN)))) > 0 Then
                    cod = Trim$(CStr(dados(i, COL_LOTE)))
                    If Len(cod) > 0 Then
                        If NucleoLote(cod) = lote Then
                            r = CLng(Val(dados(i, COL_RUN)))
                            dt = dados(i, COL_DATA)
                            If Not d.Exists(r) Then
                                d.Add r, dt
                            ElseIf IsDate(dt) Then
                                If Not IsDate(d(r)) Then
                                    d(r) = dt
                                ElseIf CDate(dt) < CDate(d(r)) Then
                                    d(r) = dt
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next i
    End If
    n = d.Count
    If n > 0 Then
        ReDim runs(1 To n)
        For Each k In d.Keys
            a = a + 1: runs(a) = CLng(k)
        Next k
        For a = 2 To n                                  ' insercao: RUN crescente
            tmp = runs(a): b = a - 1
            Do While b >= 1
                If runs(b) <= tmp Then Exit Do
                runs(b + 1) = runs(b): b = b - 1
            Loop
            runs(b + 1) = tmp
        Next a
        Dim nTodasLib As Long
        nTodasLib = n
        ' as 200 primeiras (como as formulas); 23/11/2026: corrida ASSINADA nunca sai da lista -- abre espaco tirando as
        ' mais novas sem assinatura (um manual antigo que entra no meio nao empurra uma assinatura para fora)
        Dim assin As Object, vA As Variant, vCF As Variant, aa As Long, jj As Long, resto As Long, sel() As Long, m As Long
        Set assin = CreateObject("Scripting.Dictionary")
        vA = ws.Range(ws.Cells(4, 1), ws.Cells(3 + NLB_LIBER, 1)).Value
        vCF = ws.Range(ws.Cells(4, 3), ws.Cells(3 + NLB_LIBER, 2 + NCL)).Value
        SemErro vCF                                     ' ADR-113: imagem na celula = valor de erro
        For aa = 1 To NLB_LIBER
            If Len(Trim$(CStr(vA(aa, 1)))) > 0 Then
                For jj = 1 To NCL
                    If Len(Trim$(CStr(vCF(aa, jj)))) > 0 Then
                        assin(CLng(Val(vA(aa, 1)))) = 1
                        Exit For
                    End If
                Next jj
            End If
        Next aa
        For a = 1 To n
            If assin.Exists(runs(a)) Then resto = resto + 1
        Next a
        ' assinatura cuja corrida nao tem mais resultado ativo (vai para o fim da lista): o espaco dela e reservado aqui,
        ' senao, com o lote acima de 200 corridas, nao sobraria linha e a assinatura sumiria da tela
        Dim reserva As Long
        For Each k In assin.Keys
            If Not d.Exists(k) Then reserva = reserva + 1
        Next k
        If reserva > NLB_LIBER - resto Then reserva = NLB_LIBER - resto
        ReDim sel(1 To n)
        For a = 1 To n
            If assin.Exists(runs(a)) Then
                m = m + 1: sel(m) = runs(a): resto = resto - 1
            ElseIf m + resto + reserva < NLB_LIBER Then
                m = m + 1: sel(m) = runs(a)
            End If
        Next a
        n = m
        ReDim out(1 To n, 1 To 2)
        For a = 1 To n
            out(a, 1) = sel(a)
            If IsDate(d(sel(a))) Then out(a, 2) = CDate(d(sel(a))) Else out(a, 2) = ""
        Next a
    End If
    prot = LiberarEscrita(ws)
    ' assinaturas pelo RUN de antes (A antigo); linha assinada sem RUN = bloco antigo -> fica na mesma posicao
    Dim velhoA As Variant, velhoCF As Variant, novoCF() As Variant, porRun As Object, j As Long, kR As Variant
    Dim temAss As Boolean, orfas As String, nOrf As Long, mudou As Boolean, livre As Long
    velhoA = ws.Range(ws.Cells(4, 1), ws.Cells(3 + NLB_LIBER, 1)).Value
    velhoCF = ws.Range(ws.Cells(4, 3), ws.Cells(3 + NLB_LIBER, 2 + NCL)).Value
    SemErro velhoCF
    Dim velhoB As Variant, nOrfNova As Long
    velhoB = ws.Range(ws.Cells(4, 2), ws.Cells(3 + NLB_LIBER, 2)).Value
    ReDim novoCF(1 To NLB_LIBER, 1 To NCL)
    Set porRun = CreateObject("Scripting.Dictionary")
    For a = 1 To NLB_LIBER
        temAss = False
        For j = 1 To NCL
            If Len(Trim$(CStr(velhoCF(a, j)))) > 0 Then temAss = True
        Next j
        If temAss Then
            If Len(Trim$(CStr(velhoA(a, 1)))) > 0 Then
                kR = CLng(Val(velhoA(a, 1)))
                If Not porRun.Exists(kR) Then porRun.Add kR, a
            Else
                For j = 1 To NCL: novoCF(a, j) = velhoCF(a, j): Next j
            End If
        End If
    Next a
    For a = 1 To n
        kR = CLng(out(a, 1))
        If porRun.Exists(kR) Then
            For j = 1 To NCL: novoCF(a, j) = velhoCF(porRun(kR), j): Next j
            If porRun(kR) <> a Then mudou = True
            porRun.Remove kR
        End If
    Next a
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + NLB_LIBER, 2)).ClearContents
    If n > 0 Then ws.Range(ws.Cells(4, 1), ws.Cells(3 + n, 2)).Value = out
    ' RUN assinado que saiu da lista (o unico resultado ativo foi inativado, mudou de lote...): vai para o fim
    livre = n
    For Each kR In porRun.Keys
        livre = livre + 1
        If livre > NLB_LIBER Then Exit For
        ws.Cells(3 + livre, 1).Value = kR
        ws.Cells(3 + livre, 2).Value = "(sem resultado ativo)"
        For j = 1 To NCL: novoCF(livre, j) = velhoCF(porRun(kR), j): Next j
        orfas = orfas & IIf(Len(orfas) > 0, ", ", "") & kR
        nOrf = nOrf + 1
        If CStr(velhoB(porRun(kR), 1)) <> "(sem resultado ativo)" Then nOrfNova = nOrfNova + 1   ' trilha so na 1a vez
        mudou = True
    Next kR
    ' ADR-113: so regrava as assinaturas quando alguma mudou de linha -- a imagem dentro da celula vira erro ao passar
    ' por .Value e e refeita pelo login (RedesenharAssinaturas, abaixo)
    If mudou Then ws.Range(ws.Cells(4, 3), ws.Cells(3 + NLB_LIBER, 2 + NCL)).Value = novoCF
    ' ADR-053: a lista cabe 200 corridas. Passando disso, DIZER -- antes o lote
    ' longo simplesmente nao mostrava as corridas novas para assinar.
    If nTodasLib > NLB_LIBER Then
        ws.Range(LIB_AVISO).Value = ChrW(9888) & " O lote " & lote & " tem " & nTodasLib & _
            " corridas; esta lista mostra as " & NLB_LIBER & " primeiras. Assine e arquive " & _
            "antes de continuar, ou troque de lote."
    Else
        ws.Range(LIB_AVISO).Value = ""
    End If
    If nOrf > 0 Then
        ws.Range(LIB_AVISO).Value = Trim$(ws.Range(LIB_AVISO).Value & " " & ChrW(9888) & " Assinatura de corrida que saiu da " & _
            "lista (sem resultado ativo): RUN " & orfas & " -- mantida no fim da lista.")
        If nOrfNova > 0 Then mAuditoria.Auditar mAuditoria.CAT_CONFIG, "LIBERACAO_ASSINATURA_SEM_CORRIDA", "mLotes", 0, Empty, "", lote, 0, "", _
            "", "", "", "", "", "RUN " & orfas & ": a corrida assinada nao tem mais resultado ativo do lote em uso"
    End If
    RestaurarProtecao ws, prot
    If mudou Then mSeguranca.RedesenharAssinaturas ws      ' as imagens acompanham as linhas
    Exit Sub
fim:
    Dim nE As Long, sE As String
    nE = Err.Number: sE = Err.Description
    On Error Resume Next
    If Not ws Is Nothing Then RestaurarProtecao ws, prot
    On Error GoTo 0
    If nE <> 0 Then Err.Raise nE, "mLotes.AtualizarListaLiberacao", sE
End Sub

Public Sub FlushLoteAtual()
    ' persiste as views nos armazens (chamado no BeforeSave).
    On Error Resume Next
    Dim lote As String, i As Long
    lote = Trim$(CStr(ThisWorkbook.Names("loteCarregado").RefersToRange.Value))
    i = BlocoDoLote(lote)
    If i > 0 Then SalvarViewNoBloco i
    ' ADR-078: Media/DP ja estao na LotesStore (gravadas na digitacao); a tela do motor nao e gravada de volta
End Sub

' ============================================================================
'  LOTES AUTOMATICOS E VALIDADE (ADR-060, 03/10/2026)
'
'  Pedido do usuario: "nao precisar cadastrar lotes". Todo lote que chega pelo
'  INTERFACEAMENTO com analito cadastrado entra sozinho no cadastro (Configuracao,
'  coluna C), anexado no fim, com a origem na coluna E e a validade VAZIA. Falta de
'  validade nao e aprovacao: depois de cada login e de cada ATUALIZAR DADOS o
'  sistema avisa e oferece levar o usuario ate a celula. Se ele adiar, o aviso volta
'  na proxima abertura -- a pendencia e a propria celula vazia, nao um flag.
'
'  O que NAO entra sozinho (mesmo filtro do QA I03): resultado MANUAL (lote digitado
'  errado viraria lote fantasma) e analito sem cadastro (TNIH, urina, FERR...).
'  Media/DP continuam por lote e nao sao criadas aqui (ADR-049: lote novo nasce sem
'  parametro e o Painel mostra SEM MEDIA/DP ate alguem digitar).
' ============================================================================

' Coluna inteira da tblCQ_Final como matriz 2D (1 linha tambem vira 2D).
Private Function ColunaCQ(ByVal lo As ListObject, ByVal nome As String) As Variant
    Dim v As Variant, u(1 To 1, 1 To 1) As Variant
    v = lo.ListColumns(nome).DataBodyRange.Value
    If IsArray(v) Then
        ColunaCQ = v
    Else
        u(1, 1) = v
        ColunaCQ = u
    End If
End Function

' Mesma igualdade do LoteCanonico: texto (sem caixa) ou, na falta, valor numerico.
Private Function LoteNoCadastro(ByVal lote As String, ByRef cad As Variant) As Boolean
    Dim i As Long, t As String
    For i = 1 To UBound(cad, 1)
        t = Trim$(CStr(cad(i, 1)))
        If Len(t) > 0 Then
            If StrComp(t, lote, vbTextCompare) = 0 Then LoteNoCadastro = True: Exit Function
            If IsNumeric(t) And IsNumeric(lote) Then
                If CDbl(t) = CDbl(lote) Then LoteNoCadastro = True: Exit Function
            End If
        End If
    Next i
End Function

' Ultima linha do cadastro com codigo (LCAD_R0 - 1 se vazio).
Private Function UltimaLinhaCadastro(ByRef cad As Variant) As Long
    Dim i As Long
    UltimaLinhaCadastro = LCAD_R0 - 1
    For i = UBound(cad, 1) To 1 Step -1
        If Len(Trim$(CStr(cad(i, 1)))) > 0 Then UltimaLinhaCadastro = LCAD_R0 + i - 1: Exit Function
    Next i
End Function

' Validade de verdade: data (ou numero de serie de data) positiva. Texto que
' "parece data" nao vale -- as formulas do Inicio fariam conta com ele.
Public Function ValidadeOk(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDate: ValidadeOk = (CDbl(v) > 0)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency: ValidadeOk = (CDbl(v) > 0)
    End Select
End Function

Private Function DataTexto(ByVal v As Variant) As String
    If ValidadeOk(v) Then DataTexto = Format$(CDate(CDbl(v)), "dd/mm/yyyy") Else DataTexto = Trim$(CStr(v))
End Function

' Le a tblCQ_Final e ANEXA ao cadastro os lotes que ainda nao estao nele.
' Sem dialogo e sem levantar erro (roda dentro do ATUALIZAR DADOS).
' Devolve "OK|<n>|<lote1;lote2>|<os que nao couberam>" ou "ERRO|<motivo>".
Public Function RegistrarLotesRecebidos() As String
    Dim lo As ListObject, ws As Worksheet, n As Long, i As Long, j As Long
    Dim vL As Variant, vE As Variant, vA As Variant, vO As Variant, vD As Variant
    Dim novos As Object, k As Variant, lote As String, eq As String, info As Variant
    Dim cad As Variant, ult As Long, r As Long, chaves() As String, nn As Long, tmp As String
    Dim gravados As String, fora As String, nGrav As Long, prot As Boolean, ev As Boolean
    Dim dIni As Double, dFim As Double, origem As String, nE As Long, sE As String, abriu As Boolean

    On Error GoTo falha
    Set lo = mDados.TabelaCQ()
    If lo Is Nothing Then RegistrarLotesRecebidos = "OK|0||": Exit Function
    n = lo.ListRows.Count
    If n = 0 Then RegistrarLotesRecebidos = "OK|0||": Exit Function
    vL = ColunaCQ(lo, "LOTE"): vE = ColunaCQ(lo, "EQUIPAMENTO")
    vA = ColunaCQ(lo, "ANALITO_CADASTRADO"): vO = ColunaCQ(lo, "ORIGEM_RESULTADO")
    vD = ColunaCQ(lo, "DATA_HORA")

    ' lote -> Array(1a data, ultima data, n, equipamentos)
    Set novos = CreateObject("Scripting.Dictionary")
    novos.CompareMode = 1
    For i = 1 To n
        If UCase$(Trim$(CStr(vO(i, 1)))) = "INTERFACEAMENTO" Then
            If UCase$(Trim$(CStr(vA(i, 1)))) = "SIM" Then
                lote = Trim$(CStr(vL(i, 1)))
                If Len(lote) > 0 And IsDate(vD(i, 1)) Then
                    eq = Trim$(CStr(vE(i, 1)))
                    If Not novos.Exists(lote) Then
                        novos.Add lote, Array(CDbl(CDate(vD(i, 1))), CDbl(CDate(vD(i, 1))), 0&, "")
                    End If
                    info = novos(lote)
                    If CDbl(CDate(vD(i, 1))) < info(0) Then info(0) = CDbl(CDate(vD(i, 1)))
                    If CDbl(CDate(vD(i, 1))) > info(1) Then info(1) = CDbl(CDate(vD(i, 1)))
                    info(2) = info(2) + 1
                    If Len(eq) > 0 And InStr(1, "|" & info(3) & "|", "|" & eq & "|", vbTextCompare) = 0 Then
                        info(3) = info(3) & IIf(Len(info(3)) > 0, "|", "") & eq
                    End If
                    novos(lote) = info
                End If
            End If
        End If
    Next i

    Set ws = ThisWorkbook.Sheets(LCAD_ABA)
    cad = ws.Range(ws.Cells(LCAD_R0, LCAD_C_LOTE), ws.Cells(LCAD_R1, LCAD_C_LOTE)).Value
    ' so os que nao estao no cadastro, em ordem do 1o resultado
    ReDim chaves(1 To novos.Count + 1)
    For Each k In novos.Keys
        If Not LoteNoCadastro(CStr(k), cad) Then nn = nn + 1: chaves(nn) = CStr(k)
    Next k
    If nn = 0 Then RegistrarLotesRecebidos = "OK|0||": Exit Function
    For i = 2 To nn
        tmp = chaves(i): j = i - 1
        Do While j >= 1
            If novos(chaves(j))(0) <= novos(tmp)(0) Then Exit Do
            chaves(j + 1) = chaves(j): j = j - 1
        Loop
        chaves(j + 1) = tmp
    Next i

    ult = UltimaLinhaCadastro(cad)
    ev = Application.EnableEvents
    Application.EnableEvents = False
    prot = LiberarEscrita(ws): abriu = True
    For i = 1 To nn
        info = novos(chaves(i))
        r = ult + 1
        If r > LCAD_R1 Then
            fora = fora & IIf(Len(fora) > 0, ";", "") & chaves(i)
        Else
            dIni = info(0): dFim = info(1)
            origem = "automático em " & Format$(Date, "dd/mm/yyyy") & " · " & info(2) & " resultado(s) de " & _
                     Format$(CDate(dIni), "dd/mm/yyyy") & " a " & Format$(CDate(dFim), "dd/mm/yyyy") & _
                     IIf(Len(info(3)) > 0, " · " & Replace(info(3), "|", ", "), "")
            ws.Cells(r, LCAD_C_LOTE).NumberFormat = "@"
            ws.Cells(r, LCAD_C_LOTE).Value = chaves(i)
            ws.Cells(r, LCAD_C_VAL).ClearContents
            ws.Cells(r, LCAD_C_ORIG).Value = origem
            ws.Cells(r, LCAD_C_SOMBRA).ClearContents
            ws.Cells(r, LCAD_C_NAOMON).ClearContents      ' ADR-114: lote novo chega monitorado
            ws.Cells(r, LCAD_C_NMSOMBRA).ClearContents
            ult = r
            nGrav = nGrav + 1
            gravados = gravados & IIf(Len(gravados) > 0, ";", "") & chaves(i)
        End If
    Next i
    RestaurarProtecao ws, prot: abriu = False
    Application.EnableEvents = ev

    ' trilha: um evento por lote (fora do bloco destravado -- Auditar cuida da propria aba)
    On Error Resume Next
    For i = 1 To nn
        If InStr(1, ";" & gravados & ";", ";" & chaves(i) & ";", vbTextCompare) > 0 Then
            info = novos(chaves(i))
            mAuditoria.Auditar mAuditoria.CAT_CONFIG, "LOTE_CADASTRADO", "mLotes", 0, CDate(info(0)), _
                Replace(info(3), "|", ", "), chaves(i), 0, "", Empty, Empty, "", "SEM_VALIDADE", "AUTOMATICO", _
                "Lote recebido do interfaceamento (" & info(2) & " resultado(s), de " & Format$(CDate(info(0)), "dd/mm/yyyy") & _
                " a " & Format$(CDate(info(1)), "dd/mm/yyyy") & ") registrado automaticamente; validade pendente."
        End If
    Next i
    If Len(fora) > 0 Then mAuditoria.RegistrarLog "LOTE_NAO_CADASTRADO", "Cadastro cheio (100 lotes): " & fora
    If nGrav > 0 Then mLotesBlocos.SincronizarBlocos      ' ADR-074: cada lote novo ganha o seu bloco na aba Analitos
    On Error GoTo 0
    InvalidarLotes
    RegistrarLotesRecebidos = "OK|" & nGrav & "|" & gravados & "|" & fora
    Exit Function
falha:
    nE = Err.Number: sE = Err.Description
    On Error Resume Next
    If abriu Then RestaurarProtecao ws, prot
    Application.EnableEvents = True
    RegistrarLotesRecebidos = "ERRO|" & nE & ": " & sE
End Function

' ADR-114 (11/12/2026, pedido do usuario): lote marcado com X na coluna G do cadastro = "QC nao monitorado por esse
' sistema": a validade deixa de ser cobrada (aviso do login e do ATUALIZAR). So isso -- os resultados do lote continuam
' na estatistica, no LJ e no Westgard como antes (o lote nao sai do cadastro: a posicao da linha enderessa as stores).
Public Function NaoMonitorado(ByVal v As Variant) As Boolean
    On Error Resume Next
    NaoMonitorado = (UCase$(Trim$(CStr(v))) = "X")
End Function

' Lotes do cadastro sem validade valida. "<n>|<lote1;lote2>" (so leitura). Lote nao monitorado (G = X) nao conta.
Public Function LotesSemValidade() As String
    Dim ws As Worksheet, v As Variant, i As Long, n As Long, lista As String
    On Error GoTo fim
    Set ws = ThisWorkbook.Sheets(LCAD_ABA)
    v = ws.Range(ws.Cells(LCAD_R0, LCAD_C_LOTE), ws.Cells(LCAD_R1, LCAD_C_NAOMON)).Value
    For i = 1 To UBound(v, 1)
        If Len(Trim$(CStr(v(i, 1)))) > 0 And Not NaoMonitorado(v(i, LCAD_C_NAOMON - LCAD_C_LOTE + 1)) Then
            If Not ValidadeOk(v(i, 2)) Then
                n = n + 1
                lista = lista & IIf(Len(lista) > 0, ";", "") & Trim$(CStr(v(i, 1)))
            End If
        End If
    Next i
fim:
    LotesSemValidade = n & "|" & lista
End Function

Private Function PrimeiraLinhaSemValidade() As Long
    Dim ws As Worksheet, v As Variant, i As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(LCAD_ABA)
    v = ws.Range(ws.Cells(LCAD_R0, LCAD_C_LOTE), ws.Cells(LCAD_R1, LCAD_C_NAOMON)).Value
    For i = 1 To UBound(v, 1)
        If Len(Trim$(CStr(v(i, 1)))) > 0 And Not ValidadeOk(v(i, 2)) _
           And Not NaoMonitorado(v(i, LCAD_C_NAOMON - LCAD_C_LOTE + 1)) Then
            PrimeiraLinhaSemValidade = LCAD_R0 + i - 1: Exit Function
        End If
    Next i
End Function

' Texto do aviso (o mesmo no login e depois do ATUALIZAR DADOS).
Public Function TextoAvisoValidade() As String
    Dim r As String, n As Long, lista As String
    r = LotesSemValidade()
    n = CLng(Val(Split(r, "|")(0)))
    If n = 0 Then Exit Function
    lista = Replace(Split(r, "|")(1), ";", ", ")
    TextoAvisoValidade = IIf(n = 1, "Detectei um lote de controle SEM DATA DE VALIDADE:", _
                                    "Detectei " & n & " lotes de controle SEM DATA DE VALIDADE:") & vbCrLf & vbCrLf & _
        "     " & lista & vbCrLf & vbCrLf & _
        "O cadastro do lote é automático, mas a validade precisa ser informada por você (bula/rótulo do controle)." & vbCrLf & _
        "NÃO é recomendado — não devemos trabalhar sem registrar a data de validade." & vbCrLf & vbCrLf & _
        "RECOMENDADO: vamos inserir agora?"
End Function

' Depois do login e do ATUALIZAR DADOS. Nunca em automacao (modal invisivel trava o
' Excel) e nunca no meio de uma operacao.
Public Sub AvisarLotesSemValidade()
    Dim t As String, resp As VbMsgBoxResult
    If Not Application.Interactive Then Exit Sub
    If mApp.Ocupado() Then Exit Sub
    t = TextoAvisoValidade()
    If Len(t) = 0 Then Exit Sub
    resp = MsgBox(t, vbYesNo + vbExclamation + vbDefaultButton1, "Lotes — validade pendente")
    ResponderAvisoValidade (resp = vbYes)
End Sub

' Nucleo da resposta, sem a pergunta (o QA chama este).
Public Sub ResponderAvisoValidade(ByVal inserirAgora As Boolean)
    Dim lista As String
    If inserirAgora Then
        IrValidadeLotes
        Exit Sub
    End If
    lista = Replace(Split(LotesSemValidade(), "|")(1), ";", ", ")
    On Error Resume Next
    mAuditoria.Auditar mAuditoria.CAT_CONFIG, "VALIDADE_LOTE_ADIADA", "mLotes", 0, Empty, "", "", 0, "", _
                       Empty, Empty, "", "SEM_VALIDADE", "", "Usuario adiou o registro da validade: " & lista
    On Error GoTo 0
    If Application.Interactive Then
        MsgBox "NÃO é recomendado trabalhar sem a data de validade do lote." & vbCrLf & vbCrLf & _
               "Lote(s) sem validade: " & lista & vbCrLf & vbCrLf & _
               "Este aviso vai aparecer de novo toda vez que o arquivo for aberto, até a validade ser registrada " & _
               "(Configuração > cadastro de lotes, coluna Validade).", vbCritical, "Lotes — validade pendente"
    End If
End Sub

' Leva o usuario a celula da validade do primeiro lote pendente.
Public Sub IrValidadeLotes()
    Dim r As Long
    r = PrimeiraLinhaSemValidade()
    If r = 0 Then r = LCAD_R0
    mApp.Ir LCAD_ABA, "D" & r
    Application.StatusBar = "Digite a VALIDADE (dd/mm/aaaa) na coluna D de cada lote sem validade — " & _
                            "fica registrado na trilha de auditoria."
End Sub

' Worksheet_Change da Configuracao, coluna D do cadastro: confere e registra.
' O valor ANTERIOR vem da coluna-sombra AD (oculta), que sobrevive a reset do VBA.
Public Sub ValidadeEditada(ByVal Target As Range)
    Dim ws As Worksheet, alvo As Range, c As Range, r As Long, lote As String
    Dim antes As Variant, depois As Variant, prot As Boolean, ev As Boolean
    Set ws = ThisWorkbook.Sheets(LCAD_ABA)
    Set alvo = Intersect(Target, ws.Range(ws.Cells(LCAD_R0, LCAD_C_VAL), ws.Cells(LCAD_R1, LCAD_C_VAL)))
    If alvo Is Nothing Then Exit Sub
    ev = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo fim
    prot = LiberarEscrita(ws)
    For Each c In alvo.Cells
        r = c.Row
        lote = Trim$(CStr(ws.Cells(r, LCAD_C_LOTE).Value))
        antes = ws.Cells(r, LCAD_C_SOMBRA).Value
        depois = c.Value
        If Len(Trim$(CStr(depois))) > 0 And Not ValidadeOk(depois) Then
            ' texto ou data invalida (colagem passa por cima da validacao de dados): volta
            c.Value = antes
            Avisar "Validade inválida para o lote " & lote & ": '" & CStr(depois) & "'." & vbCrLf & _
                   "Digite uma data (dd/mm/aaaa).", vbExclamation
        ElseIf DataTexto(antes) <> DataTexto(depois) Then
            If ValidadeOk(depois) Then c.NumberFormat = "dd/mm/yyyy"
            ws.Cells(r, LCAD_C_SOMBRA).Value = depois
            If Len(lote) > 0 Then
                mAuditoria.Auditar mAuditoria.CAT_CONFIG, "VALIDADE_LOTE_ALTERADA", "mLotes", 0, Empty, "", lote, 0, "", _
                    DataTexto(antes), DataTexto(depois), "", "", "", _
                    "Validade do lote " & lote & ": " & IIf(Len(DataTexto(antes)) = 0, "(vazia)", DataTexto(antes)) & _
                    " -> " & IIf(Len(DataTexto(depois)) = 0, "(vazia)", DataTexto(depois))
            End If
        End If
    Next c
fim:
    RestaurarProtecao ws, prot
    Application.EnableEvents = ev
End Sub

' ADR-114: Worksheet_Change da Configuracao, coluna G do cadastro (X = QC nao monitorado). Aceita so X ou vazio
' (colagem passa por cima da validacao de dados) e so em linha com lote; registra na trilha so quando o estado MUDA
' (o "antes" vem da coluna-sombra AE, oculta). Um aviso por edicao, nao um por celula.
Public Sub NaoMonitoradoEditado(ByVal Target As Range)
    Dim ws As Worksheet, alvo As Range, c As Range, lote As String, marcado As Boolean, antes As Boolean
    Dim prot As Boolean, ev As Boolean, nRuim As Long, nSemLote As Long
    Set ws = ThisWorkbook.Sheets(LCAD_ABA)
    Set alvo = Intersect(Target, ws.Range(ws.Cells(LCAD_R0, LCAD_C_NAOMON), ws.Cells(LCAD_R1, LCAD_C_NAOMON)))
    If alvo Is Nothing Then Exit Sub
    ev = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo fim
    prot = LiberarEscrita(ws)
    For Each c In alvo.Cells
        lote = Trim$(CStr(ws.Cells(c.Row, LCAD_C_LOTE).Value))
        antes = NaoMonitorado(ws.Cells(c.Row, LCAD_C_NMSOMBRA).Value)
        If Len(Trim$(CStr(c.Value))) > 0 And Not NaoMonitorado(c.Value) Then
            If antes Then c.Value = "X" Else c.ClearContents    ' valor invalido: volta ao que era
            nRuim = nRuim + 1
        ElseIf Len(lote) = 0 Then
            If Len(Trim$(CStr(c.Value))) > 0 Then nSemLote = nSemLote + 1
            c.ClearContents                                    ' sem lote na linha: nada a marcar
            ws.Cells(c.Row, LCAD_C_NMSOMBRA).ClearContents
        Else
            marcado = NaoMonitorado(c.Value)
            If marcado Then c.Value = "X"
            If marcado <> antes Then
                ws.Cells(c.Row, LCAD_C_NMSOMBRA).Value = IIf(marcado, "X", Empty)
                mAuditoria.Auditar mAuditoria.CAT_CONFIG, IIf(marcado, "LOTE_NAO_MONITORADO", "LOTE_MONITORADO"), _
                    "mLotes", 0, Empty, "", lote, 0, "", IIf(marcado, "", "X"), IIf(marcado, "X", ""), "", "", "", _
                    "Lote " & lote & IIf(marcado, ": marcado como QC não monitorado por esse sistema (a validade deixa de ser cobrada)", _
                                                   ": volta a ser monitorado (a validade volta a ser cobrada)")
            End If
        End If
    Next c
fim:
    RestaurarProtecao ws, prot
    Application.EnableEvents = ev
    If nRuim > 0 Then Avisar "Na coluna 'QC não monitorado por esse sistema' use só X (ou deixe vazio).", vbExclamation
    If nSemLote > 0 Then Avisar "Só dá para marcar 'QC não monitorado' numa linha que já tem o código do lote.", vbExclamation
End Sub

' ============================ ADR-073: CENTRAL DE LIMITES POR LOTE ============================
' A aba Analitos e a central: o usuario escolhe o lote em edicao (nome loteEdicao, na propria aba),
' digita Media/DP (ou preenche os VAZIOS pelos 20 primeiros resultados do lote no CIQ) e cada linha
' gravada na LotesStore leva o RETRATO da especificacao vigente naquele momento (fonte, ano da
' referencia, ETp, CVTp), quem e quando -- se a referencia mudar depois, o registro do lote continua
' dizendo com base em que ele foi avaliado.

' Coluna da aba Analitos pelo CABECALHO da linha 3 (as duas pastas tem layouts diferentes).
Private Function ColAnalitos(ByVal wa As Worksheet, ParamArray rotulos() As Variant) As Long
    Dim j As Long, s As String, r As Variant
    For j = 1 To 60
        s = UCase$(Replace(Trim$(CStr(wa.Cells(3, j).Value)), "  ", " "))
        For Each r In rotulos
            If Left$(s, Len(r)) = r Then ColAnalitos = j: Exit Function
        Next r
    Next j
End Function

' Retrato da especificacao do analito da linha (fonte, ano, ETp, CVTp), como esta AGORA na aba Analitos.
Private Function EspecDaLinha(ByVal wa As Worksheet, ByVal linha As Long) As Variant
    Dim cF As Long, cE As Long, cC As Long, fonte As String, ano As Variant, etp As Variant, cv As Variant
    cF = ColAnalitos(wa, "ESPQ FONTE", "ETP FONTE")
    cE = ColAnalitos(wa, "ETP EM USO", "ETP FINAL")
    cC = ColAnalitos(wa, "CVTP%", "CVTP %")
    If cF > 0 Then fonte = Trim$(CStr(wa.Cells(linha, cF).Value))
    If cE > 0 Then etp = wa.Cells(linha, cE).Value
    If cC > 0 Then
        cv = wa.Cells(linha, cC).Value
    ElseIf UCase$(fonte) = "CLIA" Then
        cv = wa.Cells(linha, ColAnalitos(wa, "LIM CV CLIA")).Value
    ElseIf UCase$(fonte) = "VB" Then
        cv = wa.Cells(linha, ColAnalitos(wa, "LIM CV VB")).Value
    End If
    ano = AnoEspecificacao(wa)
    If Not NumeroValido(etp) Then etp = "-"
    If Not NumeroValido(cv) Then cv = "-"
    EspecDaLinha = Array(IIf(fonte = "", "-", fonte), ano, etp, cv)
End Function

' Ano da referencia. ADR-074: os anos CLIA e VB do lote em analise (nomes anoCLIAemUso/anoVBemUso, que
' leem o bloco do lote na aba Analitos). Antes da migracao: a celula a direita de "ESPECIFICACOES DO ANO"
' (Bioquimica). Sem nenhum dos dois, "-".
Private Function AnoEspecificacao(ByVal wa As Worksheet) As Variant
    Dim j As Long, a As Variant, b As Variant
    a = CVErr(xlErrNA): b = CVErr(xlErrNA)
    On Error Resume Next
    a = wa.Evaluate("anoCLIAemUso")
    b = wa.Evaluate("anoVBemUso")
    On Error GoTo 0
    If Not IsError(a) And Not IsError(b) Then
        If Len(Trim$(CStr(a))) > 0 Then AnoEspecificacao = "CLIA " & CStr(a) & " · VB " & CStr(b): Exit Function
    End If
    AnoEspecificacao = "-"
    For j = 1 To 40
        If UCase$(Trim$(CStr(wa.Cells(2, j).Value))) Like "ESPECIFICA*DO ANO*" Then
            Dim k As Long
            For k = j + 1 To j + 3
                If Len(Trim$(CStr(wa.Cells(2, k).Value))) > 0 Then AnoEspecificacao = wa.Cells(2, k).Value: Exit Function
            Next k
        End If
    Next j
End Function

' Seletor da aba Analitos (loteEdicao) mudou: e o mesmo que escolher o lote no Painel (H3).
Public Sub LoteEdicaoMudou()
    Dim v As String, cad As Variant, ev As Boolean
    On Error GoTo fim
    v = LoteCanonico(ThisWorkbook.Names("loteEdicao").RefersToRange.Value)
    If v = "" Then Exit Sub
    cad = ThisWorkbook.Names("regLoteCol").RefersToRange.Value
    ev = Application.EnableEvents
    Application.EnableEvents = False
    If Not LoteNoCadastro(v, cad) Then
        ThisWorkbook.Names("loteEdicao").RefersToRange.Value = "'" & LoteParamTela()
        Application.EnableEvents = ev
        Avisar "O lote '" & v & "' nao esta no cadastro de lotes (Configuracao). Cadastre-o antes.", vbExclamation
        Exit Sub
    End If
    GravarLoteSel v
    Application.EnableEvents = ev
    TrocarLoteAnalise
    Exit Sub
fim:
    Application.EnableEvents = True
End Sub

' Escreve o lote no seletor da aba Analitos (se o nome existir), sem disparar eventos.
Private Sub EscreverLoteEdicao(ByVal lote As String)
    Dim ev As Boolean, rg As Range
    On Error Resume Next
    Set rg = ThisWorkbook.Names("loteEdicao").RefersToRange
    If rg Is Nothing Then Exit Sub
    ev = Application.EnableEvents
    Application.EnableEvents = False
    rg.NumberFormat = "@"
    rg.Value = lote
    Application.EnableEvents = ev
End Sub

' Resumo do registro do lote (aba Analitos, ao lado do seletor).
Public Function RegistroLote(ByVal lote As Variant) As String
    Dim l As String, i As Long, n As Long, nTot As Long, wa As Worksheet, nomes As Variant, k As String, r As Long
    Dim quando As Variant, quem As String, fontes As Object, j As Long, tem As Boolean, f As String, origens As Object
    On Error GoTo falhou
    l = Trim$(CStr(lote))
    If l = "" Then RegistroLote = "Escolha o lote ao lado.": Exit Function
    GarantirLotes
    Set wa = ThisWorkbook.Sheets(AbaEspec())
    nomes = wa.Range(wa.Cells(AN_R0, 1), wa.Cells(AN_R0 + CAP_ANALITOS - 1, 1)).Value
    Set fontes = CreateObject("Scripting.Dictionary")
    Set origens = CreateObject("Scripting.Dictionary")
    For i = 1 To CAP_ANALITOS
        If Trim$(CStr(nomes(i, 1))) <> "" Then
            nTot = nTot + 1
            k = ChaveLote(l, CStr(nomes(i, 1)))
            If mLSIdx.Exists(k) Then
                r = mLSIdx(k)
                tem = False
                For j = 0 To 5
                    If NumeroValido(mLS(r, LS_C_MED1 + j)) Then tem = True
                Next j
                If tem Then
                    n = n + 1
                    If UBound(mLS, 2) >= LS_C_ULT Then
                        f = Trim$(CStr(mLS(r, LS_C_FONTE)))
                        If f <> "" Then fontes(f & IIf(Trim$(CStr(mLS(r, LS_C_ANO))) <> "-" And Trim$(CStr(mLS(r, LS_C_ANO))) <> "", " " & CStr(mLS(r, LS_C_ANO)), "")) = 1
                        If IsDate(mLS(r, LS_C_QUANDO)) Then
                            If IsEmpty(quando) Then quando = mLS(r, LS_C_QUANDO): quem = CStr(mLS(r, LS_C_QUEM))
                            If CDate(mLS(r, LS_C_QUANDO)) > CDate(quando) Then quando = mLS(r, LS_C_QUANDO): quem = CStr(mLS(r, LS_C_QUEM))
                        End If
                        If Trim$(CStr(mLS(r, LS_C_ORIGEM))) <> "" Then origens(Trim$(CStr(mLS(r, LS_C_ORIGEM)))) = 1
                    End If
                End If
            End If
        End If
    Next i
    If n = 0 Then
        RegistroLote = "Lote " & l & ": SEM media/DP (0 de " & nTot & " analitos) -- sem limites no grafico. Digite abaixo ou use 'Preencher vazios pelo CIQ'."
        Exit Function
    End If
    RegistroLote = "Lote " & l & ": media/DP em " & n & " de " & nTot & " analitos" & _
        IIf(IsEmpty(quando), "", " · ultimo registro " & Format$(quando, "dd/mm/yyyy hh:nn:ss") & IIf(quem <> "", " por " & quem, "")) & _
        IIf(fontes.Count > 0, " · especificacao: " & Join(fontes.Keys, ", "), "") & _
        IIf(origens.Count > 0, " · origem: " & Join(origens.Keys, ", "), "")
    Exit Function
falhou:
    RegistroLote = "Registro do lote indisponivel: " & Err.Description
End Function

' Botao da aba Analitos: preenche SO os Media/DP vazios do lote em edicao com a media e o DP dos
' 20 PRIMEIROS resultados daquele lote no CIQ (Ativos, ordem de RUN), por analito e nivel, no
' equipamento do filtro do Painel (Bioquimica: DIMENSION 1/2). Nunca sobrescreve o que foi digitado;
' com menos de 20 resultados a celula fica vazia. Grava pelo caminho normal (store + auditoria).
Public Sub PreencherVaziosPeloCIQ()
    Dim lote As String, r As String, p() As String
    lote = LoteParamTela()
    If lote = "" Then Avisar "Escolha o lote em edicao (aba Analitos, ao lado do titulo).", vbExclamation: Exit Sub
    If MsgBox("Preencher os Media/DP VAZIOS do lote " & lote & " com a media e o DP dos " & N_CIQ_ALVO & _
              " primeiros resultados dele no CIQ?" & vbCrLf & vbCrLf & _
              "O que ja foi digitado NAO e alterado. Revise os valores antes de usar.", _
              vbQuestion + vbYesNo, "Media/DP pelo CIQ") <> vbYes Then Exit Sub
    mApp.InicioUsuario "Calculando media/DP do lote " & lote & "..."
    r = PreencherVaziosCIQ()
    mApp.fim
    If Left$(r, 5) = "ERRO|" Then
        Avisar "Falha ao calcular media/DP do lote " & lote & ": " & Mid$(r, 6), vbCritical
        Exit Sub
    End If
    p = Split(r, "|")
    Avisar p(1) & " par(es) analito/nivel preenchido(s) no lote " & lote & "." & _
           IIf(CLng(p(2)) > 0, vbCrLf & p(2) & " par(es) ficaram vazios: menos de " & N_CIQ_ALVO & " resultados.", "") & _
           vbCrLf & "Revise os valores na aba Analitos.", vbInformation
End Sub

' Nucleo do preenchimento do lote EM TELA (loteParam), sem dialogo: "OK|preenchidos|sem dado" ou "ERRO|msg".
Public Function PreencherVaziosCIQ() As String
    If LoteParamTela() = "" Then PreencherVaziosCIQ = "ERRO|nenhum lote em edicao": Exit Function
    PreencherVaziosCIQ = PreencherVaziosCIQLote(LoteParamTela())
End Function

' ADR-074: o mesmo preenchimento para QUALQUER lote (botao de cada bloco da aba Analitos). Decide o que
' esta vazio pela LotesStore (nao pela tela) e grava direto nela, par a par (Media e DP do nivel), com o
' retrato da especificacao do BLOCO do lote (sem bloco: a da aba do motor).
Public Function PreencherVaziosCIQLote(ByVal lote As String) As String
    Dim wa As Worksheet, dados As Variant, i As Long, j As Long, eq As String, an As String
    Dim nomes As Variant, k As String, acc As Object, nv As Long, esp As Variant, origem As String
    Dim cont As Long, falta As Long, m As Double, s As Double
    lote = Trim$(lote)
    If lote = "" Then PreencherVaziosCIQLote = "ERRO|lote vazio": Exit Function
    On Error GoTo falha
    Set wa = ThisWorkbook.Sheets(AbaEspec())
    eq = UCase$(Trim$(mEstatistica.EquipFiltro()))
    dados = mDados.CarregarDB()
    Set acc = CreateObject("Scripting.Dictionary")           ' "ANALITO|NIVEL" -> Collection de Array(run, ordem, valor)
    acc.CompareMode = 1
    If Not IsEmpty(dados) Then
        For i = 1 To UBound(dados, 1)
            If StrComp(Trim$(CStr(dados(i, COL_LOTE))), lote, vbTextCompare) <> 0 Then GoTo prox
            If CStr(dados(i, COL_STATUS)) <> ST_ATIVO Then GoTo prox
            If Len(eq) > 0 Then
                If UCase$(Trim$(CStr(dados(i, COL_EQUIP)))) <> eq Then GoTo prox
            End If
            If Not NumeroValido(dados(i, COL_RESULT)) Then GoTo prox
            k = UCase$(Trim$(CStr(dados(i, COL_ANALITO)))) & "|" & Trim$(CStr(dados(i, COL_NIVEL)))
            If Not acc.Exists(k) Then acc.Add k, New Collection
            acc(k).Add Array(CDbl(Val(CStr(dados(i, COL_RUN)))), CDbl(i), CDbl(dados(i, COL_RESULT)))
prox:
        Next i
    End If
    origem = "CIQ: " & N_CIQ_ALVO & " primeiros resultados" & IIf(Len(eq) > 0, " (" & eq & ")", "")
    nomes = wa.Range(wa.Cells(AN_R0, 1), wa.Cells(AN_R0 + CAP_ANALITOS - 1, 1)).Value
    For i = 1 To CAP_ANALITOS
        an = Trim$(CStr(nomes(i, 1)))
        If an <> "" Then
            esp = Empty
            For nv = 1 To 3
                j = (nv - 1) * 2 + 1
                If Len(Trim$(CStr(ValorNaStore(lote, an, j)))) = 0 And Len(Trim$(CStr(ValorNaStore(lote, an, j + 1)))) = 0 Then
                    k = UCase$(an) & "|" & nv
                    If acc.Exists(k) Then
                        If PrimeirosN(acc(k), N_CIQ_ALVO, m, s) Then
                            If IsEmpty(esp) Then
                                esp = mLotesBlocos.EspecDoLote(lote, an)
                                If IsEmpty(esp) Then esp = EspecDaLinha(wa, AN_R0 + i - 1)
                            End If
                            GravarParametroStore lote, an, j, m, esp, origem
                            GravarParametroStore lote, an, j + 1, s, esp, origem
                            cont = cont + 1
                        Else
                            falta = falta + 1
                        End If
                    End If
                End If
            Next nv
        End If
    Next i
    If cont > 0 Then
        mAuditoria.Auditar mAuditoria.CAT_CONFIG, "PARAMETRO_LOTE_CALCULADO", "mLotes", _
            0, Empty, "", lote, 0, "", "", cont & " par(es) analito/nivel", "", "", "Media/DP", _
            "Media/DP VAZIOS do lote " & lote & " preenchidos pelos " & N_CIQ_ALVO & " primeiros resultados do CIQ" & _
            IIf(Len(eq) > 0, " em " & eq, "") & " (" & cont & " par(es); " & falta & " com menos de " & N_CIQ_ALVO & ")."
        InvalidarLotes
        If StrComp(lote, LoteParamTela(), vbTextCompare) = 0 Then CarregarParametrosView lote   ' a tela do motor acompanha
        mEstatistica.InvalidarParametros
        mEstatistica.RecalcularAnalitoAtual
    End If
    AtualizarResumoLote
    If cont > 0 Then mLotesBlocos.EscreverValoresDoLote lote          ' ADR-076: valores no bloco do lote
    PreencherVaziosCIQLote = "OK|" & cont & "|" & falta
    Exit Function
falha:
    PreencherVaziosCIQLote = "ERRO|" & Err.Description
End Function

' Media e DP (amostral) dos n PRIMEIROS da colecao, na ordem (RUN, linha). False com menos de n.
Private Function PrimeirosN(ByVal col As Collection, ByVal n As Long, ByRef m As Double, ByRef s As Double) As Boolean
    Dim a() As Variant, i As Long, j As Long, t As Variant, soma As Double, q As Double
    If col.Count < n Then Exit Function
    ReDim a(1 To col.Count)
    For i = 1 To col.Count
        a(i) = col(i)
    Next i
    For i = 2 To col.Count                                      ' insercao: estavel, poucos itens
        t = a(i)
        j = i - 1
        Do While j >= 1
            If a(j)(0) < t(0) Or (a(j)(0) = t(0) And a(j)(1) <= t(1)) Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i
    For i = 1 To n
        soma = soma + a(i)(2)
    Next i
    m = soma / n
    For i = 1 To n
        q = q + (a(i)(2) - m) ^ 2
    Next i
    s = Sqr(q / (n - 1))
    If s <= 0 Then Exit Function
    PrimeirosN = True
End Function

' ============================ ADR-076: PREENCHIMENTO INICIAL (VALORES DE TESTE) ============================
' Pedido do usuario (15/10/2026): ao trocar de lote no Painel os limites sumiam porque so o lote em uso tinha
' Media/DP. "Insira a media calculada de cada lote; o DP pode ficar uniforme, so para teste, 1,5x o do lote
' atual -- depois eu mesmo insiro os valores corretos". Para cada lote do cadastro e cada analito x nivel com
' resultados, o que estiver VAZIO na store recebe:
'   Media = media de TODOS os resultados Ativos do proprio lote (todos os equipamentos);
'   DP    = 1,5 x o DP do lote de referencia (o lote em uso) no mesmo analito x nivel; sem ele, 1,5 x o DP dos
'           resultados do proprio lote (n >= 2); com um resultado so, 1,5 x 5% da media.
' Nunca sobrescreve. Cada linha gravada diz que e TESTE e de onde veio cada valor. Uma gravacao em bloco na
' LotesStore. Devolve "OK|lotes|medias|dp_ref|dp_proprio|dp_5pct" e, nas linhas seguintes, o detalhe
' "lote;analito;nivel;n;media;dp;fonte do DP".
Public Function PreencherLotesPeloHistorico(ByVal loteRef As String, ByVal nlv As Long) As String
    Dim dados As Variant, acc As Object, i As Long, k As String, a As Variant
    Dim ws As Worksheet, wa As Worksheet, nomes As Variant, cad As Variant, lote As String, an As String
    Dim nv As Long, j As Long, m As Double, s As Double, mR As Double, sR As Double, n As Long
    Dim idx As Object, ult As Long, r As Long, arr As Variant, novos As Object, lin As Variant
    Dim mudou As Object, origens As Object, esp As Variant, fonteDP As String, dp As Variant, temRef As Boolean
    Dim nLotes As Long, nMed As Long, nRef As Long, nProp As Long, nSem As Long, det As String
    Dim tocados As Object, vistos As Object, prot As Boolean, nE As Long, sE As String, quando As Date
    Dim c As Long, kk As Variant, out() As Variant, ri As Long, porLote As Object, usuario As String
    Dim mAntes As Variant, dAntes As Variant, bitsT As Long

    On Error GoTo falha
    loteRef = Trim$(loteRef)
    If nlv < 1 Or nlv > 3 Then nlv = 3
    quando = Now
    usuario = mAuditoria.UsuarioSistema()
    ' 1. soma, soma dos quadrados e n por LOTE|ANALITO|NIVEL (resultados Ativos, todos os equipamentos)
    dados = mDados.CarregarDB()
    Set acc = CreateObject("Scripting.Dictionary")
    acc.CompareMode = 1
    If Not IsEmpty(dados) Then
        For i = 1 To UBound(dados, 1)
            If CStr(dados(i, COL_STATUS)) = ST_ATIVO Then
                If NumeroValido(dados(i, COL_RESULT)) Then
                    k = UCase$(Trim$(CStr(dados(i, COL_LOTE)))) & "|" & UCase$(Trim$(CStr(dados(i, COL_ANALITO)))) & _
                        "|" & Trim$(CStr(dados(i, COL_NIVEL)))
                    If acc.Exists(k) Then a = acc(k) Else a = Array(0#, 0#, 0&)
                    a(0) = a(0) + CDbl(dados(i, COL_RESULT))
                    a(1) = a(1) + CDbl(dados(i, COL_RESULT)) ^ 2
                    a(2) = a(2) + 1
                    acc(k) = a
                End If
            End If
        Next i
    End If

    ' 2. a store em memoria
    Set wa = ThisWorkbook.Sheets(AbaEspec())
    Set ws = ThisWorkbook.Sheets(LS_ABA)
    nomes = wa.Range(wa.Cells(AN_R0, 1), wa.Cells(AN_R0 + CAP_ANALITOS - 1, 1)).Value
    cad = ThisWorkbook.Names("regLoteCol").RefersToRange.Value
    Set idx = IndiceStore(ws, ult)
    If ult >= LS_R0 Then arr = ws.Range(ws.Cells(LS_R0, 1), ws.Cells(ult, LS_C_ULT)).Value
    Set novos = CreateObject("Scripting.Dictionary")          ' chave -> linha nova (1..LS_C_ULT)
    Set mudou = CreateObject("Scripting.Dictionary")          ' linha existente alterada -> chave
    Set origens = CreateObject("Scripting.Dictionary")        ' chave -> texto da origem
    Set tocados = CreateObject("Scripting.Dictionary")
    Set porLote = CreateObject("Scripting.Dictionary")
    Set vistos = CreateObject("Scripting.Dictionary")
    novos.CompareMode = 1: origens.CompareMode = 1: tocados.CompareMode = 1
    vistos.CompareMode = 1: porLote.CompareMode = 1

    ' 3. cada lote do cadastro x analito x nivel vazio
    For c = 1 To UBound(cad, 1)
        lote = Trim$(CStr(cad(c, 1)))
        If lote <> "" And Not vistos.Exists(lote) Then
            vistos.Add lote, 1
            For i = 1 To CAP_ANALITOS
                an = Trim$(CStr(nomes(i, 1)))
                If an <> "" Then
                    esp = Empty
                    For nv = 1 To nlv
                        j = (nv - 1) * 2 + 1
                        mAntes = ValorNaStore(lote, an, j)
                        dAntes = ValorNaStore(lote, an, j + 1)
                        If Len(Trim$(CStr(mAntes))) = 0 Or Len(Trim$(CStr(dAntes))) = 0 Then
                            k = UCase$(lote) & "|" & UCase$(an) & "|" & nv
                            If acc.Exists(k) Then
                                a = acc(k)
                                n = a(2)
                                m = a(0) / n
                                If Len(Trim$(CStr(mAntes))) > 0 Then If NumeroValido(mAntes) Then m = CDbl(mAntes)
                                dp = Empty
                                temRef = False
                                If StrComp(lote, loteRef, vbTextCompare) <> 0 Then temRef = ParametrosLote(loteRef, an, nv, mR, sR)
                                If Len(Trim$(CStr(dAntes))) > 0 Then
                                    fonteDP = "DP ja gravado (mantido)"
                                ElseIf temRef Then
                                    dp = FATOR_DP_TESTE * sR
                                    fonteDP = "DP = 1,5 x DP do lote " & loteRef & " (em uso)"
                                    nRef = nRef + 1
                                Else
                                    s = 0
                                    If n >= 2 Then s = (a(1) - a(0) ^ 2 / n) / (n - 1)
                                    If s > 0 Then
                                        dp = FATOR_DP_TESTE * Sqr(s)
                                        fonteDP = "DP = 1,5 x DP dos " & n & " resultados do proprio lote (o lote " & loteRef & " nao tem DP)"
                                        nProp = nProp + 1
                                    ElseIf m <> 0 Then
                                        dp = FATOR_DP_TESTE * 0.05 * Abs(m)
                                        fonteDP = "DP = 1,5 x 5% da media (um resultado so; o lote " & loteRef & " nao tem DP)"
                                        nSem = nSem + 1
                                    End If
                                End If
                                ' ADR-078: o que este preenchimento poe e de TESTE -- bit 1 Media, bit 2 DP
                                bitsT = 0
                                If Len(Trim$(CStr(mAntes))) = 0 Then bitsT = 1
                                If Not IsEmpty(dp) And Len(Trim$(CStr(dAntes))) = 0 Then bitsT = bitsT Or 2
                                If IsEmpty(esp) Then
                                    esp = mLotesBlocos.EspecDoLote(lote, an)
                                    If IsEmpty(esp) Then esp = EspecDaLinha(wa, AN_R0 + i - 1)
                                End If
                                kk = ChaveLote(lote, an)
                                If idx.Exists(kk) Then
                                    r = idx(kk) - LS_R0 + 1
                                    If Len(Trim$(CStr(mAntes))) = 0 Then arr(r, LS_C_MED1 + j - 1) = m
                                    If Not IsEmpty(dp) Then arr(r, LS_C_MED1 + j) = dp
                                    arr(r, LS_C_FONTE) = esp(0): arr(r, LS_C_ANO) = esp(1)
                                    arr(r, LS_C_ETP) = esp(2): arr(r, LS_C_CVTP) = esp(3)
                                    arr(r, LS_C_QUANDO) = quando: arr(r, LS_C_QUEM) = usuario
                                    arr(r, LS_C_TESTE1 + nv - 1) = Val(CStr(arr(r, LS_C_TESTE1 + nv - 1))) Or bitsT   ' ADR-078
                                    mudou(r) = kk
                                Else
                                    If Not novos.Exists(kk) Then
                                        ReDim lin(1 To LS_C_ULT)
                                        lin(LS_C_LOTE) = lote: lin(LS_C_IDX) = i: lin(LS_C_NOME) = an: lin(LS_C_CHAVE) = kk
                                        novos.Add kk, lin
                                    End If
                                    lin = novos(kk)
                                    If Len(Trim$(CStr(mAntes))) = 0 Then lin(LS_C_MED1 + j - 1) = m
                                    If Not IsEmpty(dp) Then lin(LS_C_MED1 + j) = dp
                                    lin(LS_C_FONTE) = esp(0): lin(LS_C_ANO) = esp(1)
                                    lin(LS_C_ETP) = esp(2): lin(LS_C_CVTP) = esp(3)
                                    lin(LS_C_QUANDO) = quando: lin(LS_C_QUEM) = usuario
                                    lin(LS_C_TESTE1 + nv - 1) = Val(CStr(lin(LS_C_TESTE1 + nv - 1))) Or bitsT
                                    novos(kk) = lin
                                End If
                                origens(kk) = origens(kk) & IIf(origens(kk) <> "", " | ", "") & "N" & nv & ": " & _
                                    IIf(Len(Trim$(CStr(mAntes))) > 0, "media ja gravada (mantida)", "media de " & n & " resultado(s) do lote") & "; " & fonteDP
                                nMed = nMed + 1
                                tocados(lote) = 1
                                porLote(lote) = porLote(lote) + 1
                                det = det & vbLf & lote & ";" & an & ";" & nv & ";" & n & ";" & m & ";" & _
                                      IIf(IsEmpty(dp), "", dp) & ";" & fonteDP
                            End If
                        End If
                    Next nv
                End If
            Next i
        End If
    Next c
    If nMed = 0 Then PreencherLotesPeloHistorico = "OK|0|0|0|0|0": Exit Function

    ' 4. uma gravacao: linhas existentes alteradas e linhas novas anexadas
    For Each kk In mudou.Keys
        arr(kk, LS_C_ORIGEM) = "TESTE " & Format$(quando, "dd/mm/yyyy") & " (substituir pelos valores corretos) -- " & origens(mudou(kk))
    Next kk
    prot = LiberarEscrita(ws)
    GarantirCabecalhoTeste ws
    If mudou.Count > 0 Then ws.Range(ws.Cells(LS_R0, 1), ws.Cells(ult, LS_C_ULT)).Value = arr
    If novos.Count > 0 Then
        If ult + novos.Count > LS_R0 + LS_CAPLINHAS - 1 Then
            Err.Raise vbObjectError + 491, "mLotes.PreencherLotesPeloHistorico", "LotesStore cheia (" & LS_CAPLINHAS & " linhas)."
        End If
        ReDim out(1 To novos.Count, 1 To LS_C_ULT)
        ri = 0
        For Each kk In novos.Keys
            ri = ri + 1
            lin = novos(kk)
            lin(LS_C_ORIGEM) = "TESTE " & Format$(quando, "dd/mm/yyyy") & " (substituir pelos valores corretos) -- " & origens(kk)
            For j = 1 To LS_C_ULT
                out(ri, j) = lin(j)
            Next j
        Next kk
        ws.Range(ws.Cells(ult + 1, LS_C_LOTE), ws.Cells(ult + novos.Count, LS_C_LOTE)).NumberFormat = "@"
        ws.Range(ws.Cells(ult + 1, 1), ws.Cells(ult + novos.Count, LS_C_ULT)).Value = out
    End If
    RestaurarProtecao ws, prot
    InvalidarLotes

    ' 5. trilha por lote, blocos e motor
    For Each kk In porLote.Keys
        nLotes = nLotes + 1
        mAuditoria.Auditar mAuditoria.CAT_CONFIG, "PARAMETRO_LOTE_PREENCHIDO_HISTORICO", "mLotes", 0, Empty, "", CStr(kk), 0, "", _
            "", porLote(kk) & " par(es) analito/nivel", "", "", "Media/DP", _
            "VALORES DE TESTE no lote " & kk & ": media dos resultados do proprio lote; DP = 1,5 x o do lote " & loteRef & _
            " (em uso) ou, sem ele, 1,5 x o DP do proprio lote. Substituir pelos valores corretos."
        mLotesBlocos.EscreverValoresDoLote CStr(kk)
    Next kk
    If tocados.Exists(LoteParamTela()) Then CarregarParametrosView LoteParamTela()
    mEstatistica.InvalidarParametros
    PreencherLotesPeloHistorico = "OK|" & nLotes & "|" & nMed & "|" & nRef & "|" & nProp & "|" & nSem & det
    Exit Function
falha:
    nE = Err.Number: sE = Err.Description
    On Error Resume Next
    RestaurarProtecao ws, prot
    InvalidarLotes
    PreencherLotesPeloHistorico = "ERRO|" & nE & ": " & sE
End Function

' Lote de referencia do DP no preenchimento inicial: o lote EM USO (Configuracao C20) se ele tem DP; senao o
' lote do cadastro com mais pares Media/DP validos.
Public Function LoteReferenciaDP() As String
    Dim cad As Variant, i As Long, an As Variant, nv As Long, n As Long, melhor As Long, m As Double, s As Double
    Dim wa As Worksheet, nomes As Variant, l As String
    Set wa = ThisWorkbook.Sheets(AbaEspec())
    nomes = wa.Range(wa.Cells(AN_R0, 1), wa.Cells(AN_R0 + CAP_ANALITOS - 1, 1)).Value
    l = LoteCanonico(LoteAtivoCore())
    For Each an In nomes
        For nv = 1 To 3
            If Trim$(CStr(an)) <> "" Then If ParametrosLote(l, CStr(an), nv, m, s) Then n = n + 1
        Next nv
    Next an
    If n > 0 Then LoteReferenciaDP = l: Exit Function
    cad = ThisWorkbook.Names("regLoteCol").RefersToRange.Value
    For i = 1 To UBound(cad, 1)
        If Trim$(CStr(cad(i, 1))) <> "" Then
            n = 0
            For Each an In nomes
                For nv = 1 To 3
                    If Trim$(CStr(an)) <> "" Then If ParametrosLote(Trim$(CStr(cad(i, 1))), CStr(an), nv, m, s) Then n = n + 1
                Next nv
            Next an
            If n > melhor Then melhor = n: LoteReferenciaDP = Trim$(CStr(cad(i, 1)))
        End If
    Next i
End Function

' ============================ ADR-077: O PAINEL ACOMPANHA O LOTE ESCOLHIDO ============================
' Varredura de todos os lotes (15/10/2026): com Media/DP cadastrados, 15 de 21 lotes abriam o grafico VAZIO --
' sem ponto no filtro atual nao ha linha de media nem de limite. Lote de 2025 com o filtro "Ano 2026"; lote que so
' rodou no DIMENSION 2 com o filtro DIMENSION 1; analito em tela que o lote nao tem (lote de HbA1c com Albumina).
' So quando o filtro atual nao mostra NADA do lote escolhido:
'   equipamento -> o de mais resultados do lote (Bioquimica);
'   analito     -> o de mais resultados do lote naquele equipamento (ordem do catalogo no empate);
'   periodo     -> "Tudo" (o motor mostra as 180 corridas mais recentes do lote).
' O lote que tem dado no filtro atual nao muda nada (o lote em uso continua com o periodo que o usuario escolheu).
' Devolve True se o equipamento mudou (a Estatistica tem de ser refeita) e, em msg, o que foi ajustado.
Public Function AjustarPainelAoLote(ByVal lote As String, ByRef msg As String) As Boolean
    Dim lo As ListObject, vL As Variant, vD As Variant, vA As Variant, vE As Variant, vP As Variant
    Dim n As Long, i As Long, eq As String, an As String, eqAtual As String, anAtual As String
    Dim cntEq As Object, cntAn As Object, nomeEq As Object, k As Variant, melhor As Long, eqNovo As String
    Dim wa As Worksheet, nomes As Variant, p As Worksheet, prot As Boolean, ev As Boolean
    Dim de As Double, ate As Double, d As Double, temPer As Boolean, posNovo As Long, temFiltroEq As Boolean
    Dim partes As String, temSeletorEq As Boolean, guardou As Boolean
    ev = Application.EnableEvents
    On Error GoTo fim
    msg = ""
    lote = Trim$(lote)
    If lote = "" Then Exit Function
    Set lo = mDados.TabelaCQ()
    If lo Is Nothing Then Exit Function
    n = lo.ListRows.Count
    If n < 2 Then Exit Function
    vL = lo.ListColumns("LOTE").DataBodyRange.Value
    vD = lo.ListColumns("DATA_HORA").DataBodyRange.Value
    vA = lo.ListColumns("ANALITO").DataBodyRange.Value
    vE = lo.ListColumns("EQUIPAMENTO").DataBodyRange.Value
    vP = lo.ListColumns("PARTICIPA_ESTATISTICA").DataBodyRange.Value

    ' 1. o que o lote tem: resultados por equipamento e por equipamento|analito
    Set cntEq = CreateObject("Scripting.Dictionary"): cntEq.CompareMode = 1
    Set cntAn = CreateObject("Scripting.Dictionary"): cntAn.CompareMode = 1
    Set nomeEq = CreateObject("Scripting.Dictionary"): nomeEq.CompareMode = 1
    For i = 1 To n
        If StrComp(Trim$(CStr(vL(i, 1))), lote, vbTextCompare) = 0 Then
            If UCase$(Trim$(CStr(vP(i, 1)))) = "SIM" Then
                eq = UCase$(Trim$(CStr(vE(i, 1))))
                cntEq(eq) = cntEq(eq) + 1
                If Not nomeEq.Exists(eq) Then nomeEq.Add eq, Trim$(CStr(vE(i, 1)))
                k = eq & "|" & UCase$(Trim$(CStr(vA(i, 1))))
                cntAn(k) = cntAn(k) + 1
            End If
        End If
    Next i
    If cntEq.Count = 0 Then Exit Function                    ' lote sem resultado: nada a mostrar, nada a ajustar

    Set p = ThisWorkbook.Sheets("Painel")
    Application.EnableEvents = False
    prot = LiberarEscritaRapida(p)

    ' 2. equipamento. So a Bioquimica tem o seletor no Painel (L4); na Hematologia o selEquipamento e o
    ' EQUIPAMENTO_PADRAO da integracao (Cfg_Integracao) e NUNCA e escrito aqui (ADR-078).
    eqAtual = mEstatistica.EquipFiltro()
    temFiltroEq = (eqAtual <> "")
    temSeletorEq = TemSeletorEquipamento()
    If temFiltroEq And Not cntEq.Exists(eqAtual) And Not temSeletorEq Then
        msg = "Lote " & lote & ": nenhum resultado no equipamento " & eqAtual & " (o da integracao)."
        GoTo saida
    End If
    If temFiltroEq And temSeletorEq Then
        If Not cntEq.Exists(eqAtual) Then
            If Not guardou Then GuardarFiltroRotina lote: guardou = True
            melhor = 0
            For Each k In cntEq.Keys
                If cntEq(k) > melhor Then melhor = cntEq(k): eqNovo = CStr(k)
            Next k
            ThisWorkbook.Names("selEquipamento").RefersToRange.Value = nomeEq(eqNovo)
            eqAtual = eqNovo
            AjustarPainelAoLote = True
            partes = partes & "equipamento " & nomeEq(eqNovo) & "; "
        End If
    End If

    ' 3. analito: o em tela, se o lote tem resultado dele; senao o de mais resultados (catalogo)
    anAtual = UCase$(Trim$(CStr(ThisWorkbook.Names("selAnalito").RefersToRange.Value)))
    If Not TemContagem(cntAn, eqAtual, anAtual, temFiltroEq) Then
        Set wa = ThisWorkbook.Sheets(AbaEspec())
        nomes = wa.Range(wa.Cells(AN_R0, 1), wa.Cells(AN_R0 + CAP_ANALITOS - 1, 1)).Value
        melhor = 0
        For i = 1 To CAP_ANALITOS
            an = UCase$(Trim$(CStr(nomes(i, 1))))
            If an <> "" Then
                If ContagemAnalito(cntAn, eqAtual, an, temFiltroEq) > melhor Then
                    melhor = ContagemAnalito(cntAn, eqAtual, an, temFiltroEq): posNovo = i
                End If
            End If
        Next i
        If posNovo > 0 Then
            If Not guardou Then GuardarFiltroRotina lote: guardou = True
            p.Range("B3").Value = posNovo
            Application.Calculate                              ' C3 (selAnalito) acompanha B3
            anAtual = UCase$(Trim$(CStr(nomes(posNovo, 1))))
            partes = partes & "analito " & Trim$(CStr(nomes(posNovo, 1))) & "; "
        End If
    End If

    ' 4. periodo: ha resultado do lote (equipamento e analito em tela) dentro de De/Ate?
    de = 0: ate = 0
    If IsDate(ThisWorkbook.Names("filtroDe").RefersToRange.Value) Or IsNumeric(ThisWorkbook.Names("filtroDe").RefersToRange.Value) Then
        de = Int(CDbl(ThisWorkbook.Names("filtroDe").RefersToRange.Value))
    End If
    If IsDate(ThisWorkbook.Names("filtroAte").RefersToRange.Value) Or IsNumeric(ThisWorkbook.Names("filtroAte").RefersToRange.Value) Then
        ate = Int(CDbl(ThisWorkbook.Names("filtroAte").RefersToRange.Value))
    End If
    If de > 0 Or ate > 0 Then
        For i = 1 To n
            If StrComp(Trim$(CStr(vL(i, 1))), lote, vbTextCompare) = 0 Then
                If UCase$(Trim$(CStr(vP(i, 1)))) = "SIM" And UCase$(Trim$(CStr(vA(i, 1)))) = anAtual Then
                    If Not temFiltroEq Or UCase$(Trim$(CStr(vE(i, 1)))) = eqAtual Then
                        If IsDate(vD(i, 1)) Then
                            d = Int(CDbl(CDate(vD(i, 1))))
                            If (de = 0 Or d >= de) And (ate = 0 Or d <= ate) Then temPer = True: Exit For
                        End If
                    End If
                End If
            End If
        Next i
        If Not temPer Then
            If Not guardou Then GuardarFiltroRotina lote: guardou = True
            ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value = "Tudo (sem filtro)"     ' o rotulo da lista de K4
            mApp.AplicarFiltroAnoMes
            partes = partes & "período Tudo (o lote não tem resultado no período anterior); "
        End If
    End If
saida:
    RestaurarProtecao p, prot
    Application.EnableEvents = ev
    If Len(partes) > 0 Then msg = "Lote " & lote & ": o filtro anterior não mostrava nenhum resultado dele -- ajustado: " & _
                                  Left$(partes, Len(partes) - 2) & "."
    If guardou Then
        mAuditoria.Auditar mAuditoria.CAT_SIS, "PAINEL_FILTRO_AJUSTADO", "mLotes", 0, Empty, "", lote, 0, "", _
            FiltroRotinaGuardadoTexto(), FiltroAtualTexto(), "", "", "filtro do Painel", msg
    End If
    Exit Function
fim:
    On Error Resume Next
    RestaurarProtecao p, prot
    Application.EnableEvents = ev
End Function

Private Function ContagemAnalito(ByVal cntAn As Object, ByVal eq As String, ByVal an As String, ByVal porEq As Boolean) As Long
    Dim k As Variant
    If porEq Then
        If cntAn.Exists(eq & "|" & an) Then ContagemAnalito = cntAn(eq & "|" & an)
    Else
        For Each k In cntAn.Keys
            If Mid$(CStr(k), InStr(CStr(k), "|") + 1) = an Then ContagemAnalito = ContagemAnalito + cntAn(k)
        Next k
    End If
End Function

Private Function TemContagem(ByVal cntAn As Object, ByVal eq As String, ByVal an As String, ByVal porEq As Boolean) As Boolean
    TemContagem = (ContagemAnalito(cntAn, eq, an, porEq) > 0)
End Function

' ============================ ADR-078: AVISO E FILTRO DA ROTINA NO PAINEL ============================
' Eng_Saida linha 1 (aba tecnica): Y1 = aviso do ultimo ajuste do filtro (nome engAviso; Painel H4 e A39 mostram);
' AA1 = filtro da ROTINA, guardado antes do 1o ajuste feito por causa de outro lote (nome engFiltroRotina):
' "B3|De|Ate|Ano|Periodo|Equipamento". Volta sozinho quando o usuario retorna ao lote em uso; e esquecido quando o
' proprio usuario mexe no filtro (Painel.Worksheet_Change).
Public Sub DefinirAvisoPainel(ByVal msg As String)
    Dim ws As Worksheet, prot As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(ENG_ABA)
    If CStr(ws.Range(ENG_AVISO).Value) = msg And Len(CStr(ws.Range(ENG_AVISO).Offset(0, -1).Value)) > 0 Then Exit Sub
    prot = LiberarEscritaRapida(ws)
    ws.Range(ENG_AVISO).Offset(0, -1).Value = "aviso:"
    ws.Range(ENG_AVISO).NumberFormat = "@"
    ws.Range(ENG_AVISO).Value = msg
    RestaurarProtecao ws, prot
End Sub

Public Function AvisoPainel() As String
    On Error Resume Next
    AvisoPainel = CStr(ThisWorkbook.Sheets(ENG_ABA).Range(ENG_AVISO).Value)
End Function

Public Function FiltroRotinaGuardado() As Boolean
    FiltroRotinaGuardado = (Len(FiltroRotinaGuardadoTexto()) > 0)
End Function

Public Function FiltroRotinaGuardadoTexto() As String
    On Error Resume Next
    FiltroRotinaGuardadoTexto = Trim$(CStr(ThisWorkbook.Sheets(ENG_ABA).Range(ENG_FILTRO).Value))
End Function

' Numero com ponto decimal (Str$/Val nao dependem da configuracao regional); "" se vazio.
Private Function NumTxt(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(CStr(v))) = 0 Or Not IsNumeric(v) Then Exit Function
    End If
    If IsDate(v) Or IsNumeric(v) Then NumTxt = Trim$(Str$(CDbl(v)))
End Function

Private Function TemSeletorEquipamento() As Boolean
    On Error Resume Next
    TemSeletorEquipamento = (ThisWorkbook.Names("selEquipamento").RefersToRange.Worksheet.Name = "Painel")
End Function

Public Function FiltroAtualTexto() As String
    Dim eq As String
    On Error Resume Next
    If TemSeletorEquipamento() Then eq = Trim$(CStr(ThisWorkbook.Names("selEquipamento").RefersToRange.Value))
    FiltroAtualTexto = Trim$(CStr(ThisWorkbook.Sheets("Painel").Range("B3").Value)) & "|" & _
        NumTxt(ThisWorkbook.Names("filtroDe").RefersToRange.Value) & "|" & _
        NumTxt(ThisWorkbook.Names("filtroAte").RefersToRange.Value) & "|" & _
        Trim$(CStr(ThisWorkbook.Names("filtroAno").RefersToRange.Value)) & "|" & _
        Trim$(CStr(ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value)) & "|" & eq
End Function

' Antes do 1o ajuste por causa de OUTRO lote (nunca o lote em uso): guarda o filtro da rotina, uma vez.
Private Sub GuardarFiltroRotina(ByVal lote As String)
    Dim ws As Worksheet, prot As Boolean
    On Error Resume Next
    If FiltroRotinaGuardado() Then Exit Sub
    If StrComp(lote, LoteCanonico(LoteAtivoCore()), vbTextCompare) = 0 Then Exit Sub
    ' o filtro em tela e o da rotina so se o lote que esta saindo (a tela ainda e dele) e o lote em uso
    If StrComp(LoteParamTela(), LoteCanonico(LoteAtivoCore()), vbTextCompare) <> 0 Then Exit Sub
    Set ws = ThisWorkbook.Sheets(ENG_ABA)
    prot = LiberarEscritaRapida(ws)
    ws.Range(ENG_FILTRO).Offset(0, -1).Value = "filtro da rotina:"
    ws.Range(ENG_FILTRO).NumberFormat = "@"
    ws.Range(ENG_FILTRO).Value = FiltroAtualTexto()
    RestaurarProtecao ws, prot
End Sub

' Volta ao lote em uso: o filtro da rotina de antes (analito, periodo, equipamento). True se o equipamento mudou.
Private Function RestaurarFiltroRotina(ByRef msg As String) As Boolean
    Dim s() As String, p As Worksheet, prot As Boolean, ev As Boolean
    ev = Application.EnableEvents
    On Error GoTo fim
    msg = ""
    s = Split(FiltroRotinaGuardadoTexto(), "|")
    If UBound(s) < 5 Then EsquecerFiltroRotina: Exit Function
    Set p = ThisWorkbook.Sheets("Painel")
    Application.EnableEvents = False
    prot = LiberarEscritaRapida(p)
    If Val(s(0)) >= 1 Then
        p.Range("B3").Value = CLng(Val(s(0)))
        Application.Calculate                          ' C3 (selAnalito) acompanha B3
    End If
    If IsNumeric(s(3)) And Len(s(3)) > 0 Then
        ThisWorkbook.Names("filtroAno").RefersToRange.Value = CLng(Val(s(3)))
    Else
        ThisWorkbook.Names("filtroAno").RefersToRange.Value = s(3)
    End If
    ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value = s(4)
    If Len(s(1)) = 0 Then
        ThisWorkbook.Names("filtroDe").RefersToRange.ClearContents
    Else
        ThisWorkbook.Names("filtroDe").RefersToRange.Value = Val(s(1))
    End If
    If Len(s(2)) = 0 Then
        ThisWorkbook.Names("filtroAte").RefersToRange.ClearContents
    Else
        ThisWorkbook.Names("filtroAte").RefersToRange.Value = Val(s(2))
    End If
    If TemSeletorEquipamento() And Len(s(5)) > 0 Then
        If UCase$(Trim$(CStr(ThisWorkbook.Names("selEquipamento").RefersToRange.Value))) <> UCase$(s(5)) Then
            ThisWorkbook.Names("selEquipamento").RefersToRange.Value = s(5)
            RestaurarFiltroRotina = True
        End If
    End If
    RestaurarProtecao p, prot
    Application.EnableEvents = ev
    EsquecerFiltroRotina
    msg = "Filtro da rotina restaurado (de volta ao lote em uso)."
    Exit Function
fim:
    On Error Resume Next
    RestaurarProtecao p, prot
    Application.EnableEvents = ev
    EsquecerFiltroRotina
End Function

' O usuario mexeu no filtro (Painel): o que ele escolheu vale; o filtro guardado e o aviso saem.
Public Sub EsquecerFiltroRotina()
    Dim ws As Worksheet, prot As Boolean
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(ENG_ABA)
    If Len(CStr(ws.Range(ENG_FILTRO).Value)) = 0 And Len(CStr(ws.Range(ENG_AVISO).Value)) = 0 Then Exit Sub
    prot = LiberarEscritaRapida(ws)
    ws.Range(ENG_FILTRO).ClearContents
    ws.Range(ENG_AVISO).ClearContents
    RestaurarProtecao ws, prot
End Sub

' ADR-078: LotesStore X:Z (TESTE_N1..N3: 1 = Media de teste, 2 = DP de teste, 3 = os dois) -- cabecalho criado se
' faltar (a ordem de instalacao nao importa).
Private Sub GarantirCabecalhoTeste(ByVal ws As Worksheet)
    If Len(CStr(ws.Cells(1, LS_C_TESTE1).Value)) > 0 Then Exit Sub
    ws.Range(ws.Cells(1, LS_C_TESTE1), ws.Cells(1, LS_C_TESTE1 + 2)).Value = Array("TESTE_N1", "TESTE_N2", "TESTE_N3")
End Sub

' O nivel do lote x analito esta com valor de TESTE (ADR-076)? Para o QA e para o Painel.
Public Function AlvoDeTeste(ByVal lote As String, ByVal analito As String, ByVal nivel As Long) As Boolean
    Dim k As String
    If nivel < 1 Or nivel > 3 Then Exit Function
    GarantirLotes
    k = ChaveLote(lote, analito)
    If Not mLSIdx.Exists(k) Then Exit Function
    If UBound(mLS, 2) < LS_C_TESTE1 + nivel - 1 Then Exit Function
    AlvoDeTeste = (Val(CStr(mLS(mLSIdx(k), LS_C_TESTE1 + nivel - 1))) > 0)
End Function

' Recalcula o resumo do lote na aba Analitos (formula com mLotes.RegistroLote).
Public Sub AtualizarResumoLote()
    On Error Resume Next
    ThisWorkbook.Names("loteResumo").RefersToRange.Calculate
End Sub
