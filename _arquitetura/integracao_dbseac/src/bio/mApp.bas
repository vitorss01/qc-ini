Attribute VB_Name = "mApp"
Option Explicit
' ============================================================================
'  CASCA DA APLICACAO (ADR-050)
'
'  Toda operacao que o usuario dispara -- trocar analito, trocar lote, gravar
'  parametro, importar corridas -- passa por Inicio/Fim:
'
'    tela congelada ........ nada pisca enquanto o motor escreve
'    calculo em manual ..... cada bloco gravado NAO dispara um recalculo; um so
'                            no fim, e so do que ficou sujo
'    eventos desligados .... escrita do motor nao aciona Worksheet_Change
'    cursor de espera e mensagem na barra de status
'
'  Aninhavel: so a chamada mais externa restaura o estado anterior. Quem chama
'  Inicio TEM de chamar Fim tambem no caminho de erro (padrao abaixo); Reset
'  existe para Workbook_Open e para o botao de socorro, caso algo tenha ficado
'  preso por uma excecao.
'
'      mApp.Inicio "Carregando..."
'      On Error GoTo falha
'      ...
'  falha:
'      mApp.Fim
'      If Err.Number <> 0 Then ...
' ============================================================================
Private mNivel As Long
Private mCalc As Long
Private mTela As Boolean
Private mEvt As Boolean

Public Sub Inicio(Optional ByVal msg As String = "")
    If mNivel = 0 Then
        mCalc = Application.Calculation
        mTela = Application.ScreenUpdating
        mEvt = Application.EnableEvents
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        If mCalc <> xlCalculationManual Then Application.Calculation = xlCalculationManual
        On Error Resume Next
        Application.Cursor = xlWait
        On Error GoTo 0
    End If
    mNivel = mNivel + 1
    If Len(msg) > 0 Then Application.StatusBar = msg
End Sub

' Entrada de operacao disparada pelo USUARIO (clique, digitacao). Se o contador
' estiver preso de uma operacao anterior que morreu no meio -- por exemplo, o
' usuario apertou "Finalizar" numa caixa de erro do VBA --, o Excel ficaria em
' calculo manual, sem eventos e com a tela congelada, e o clique seguinte pareceria
' "dar erro" e mostrar a tela errada. Clique so acontece com o VBA parado: se ha
' contador aberto aqui, ele e resto. Zera e comeca limpo (ADR-053).
Public Sub InicioUsuario(Optional ByVal msg As String = "")
    If mNivel > 0 Then
        Reset
    ElseIf Application.Interactive And Not Application.EnableEvents Then
        Reset                             ' ADR-078: eventos presos de uma macro que morreu -- o fim devolve ligado
    End If
    Inicio msg
End Sub

' ADR-078: eventos desligados fora de qualquer operacao (macro interrompida, "Finalizar" numa caixa de erro)
' fazem a digitacao de Media/DP nao chegar a LotesStore -- o Worksheet_Change nao dispara. Religa e registra.
' Chamado pela navegacao (OnAction roda com eventos desligados) e pelo vigia dos graficos (OnTime).
Public Sub GarantirEventos()
    On Error Resume Next
    If mNivel > 0 Then Exit Sub
    If Not Application.Interactive Then Exit Sub
    If Application.EnableEvents Then Exit Sub
    Reset
    mAuditoria.RegistrarLog "EVENTOS_RELIGADOS", "Eventos do Excel estavam desligados fora de uma operacao; religados."
End Sub

Public Sub fim()
    If mNivel <= 0 Then mNivel = 0: Exit Sub
    mNivel = mNivel - 1
    If mNivel > 0 Then Exit Sub
    On Error Resume Next
    ' voltar ao automatico recalcula o que ficou sujo -- uma vez so
    If Application.Calculation <> mCalc Then Application.Calculation = mCalc
    Application.EnableEvents = mEvt
    Application.ScreenUpdating = mTela
    Application.Cursor = xlDefault
    Application.StatusBar = False
    mCarregando.Fechar                    ' ADR-084: reserva -- a operacao acabou (ou falhou), o indicador sai
End Sub

' Estado limpo: calculo automatico, eventos e tela ligados. Para Workbook_Open
' e para o caso de uma excecao ter pulado o Fim.
Public Sub Reset()
    mNivel = 0
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False
    mCarregando.Fechar                    ' ADR-084
End Sub

Public Function Ocupado() As Boolean
    Ocupado = (mNivel > 0)
End Function

' ============================================================================
'  NAVEGACAO E ATALHOS DE TELA (ADR-051)
' ============================================================================

' Painel!C3: o usuario escolheu o analito pelo NOME na lista suspensa. A
' celula volta a ser a formula (nome da posicao B3) e B3 recebe a posicao --
' o spinner continua valendo. Uma escolha substitui ate 39 cliques no spinner.
Public Sub AnalitoEscolhido(ByVal Cel As Range)
    Dim nome As String, idx As Variant, ws As Worksheet, prot As Boolean, calc As Long
    Set ws = Cel.Worksheet
    nome = Trim$(CStr(Cel.Value))
    Application.EnableEvents = False
    ' ADR-062: as duas escritas (formula de C3 e posicao em B3) em calculo MANUAL -- cada uma
    ' recalculava a cadeia inteira do analito em tela. Uma recalculacao so, ao religar.
    calc = Application.Calculation
    Application.Calculation = xlCalculationManual
    On Error Resume Next
    prot = LiberarEscritaRapida(ws)
    idx = Application.Match(nome, ThisWorkbook.Sheets(mLotes.AbaEspec()).Range("A4:A43"), 0)
    Cel.Formula = "=IFERROR(INDEX('" & mLotes.AbaEspec() & "'!$A$4:$A$43,$B$3),"""")"   ' ADR-074: o catalogo mora na aba do motor
    If Not IsError(idx) And Len(nome) > 0 Then ws.Range("B3").Value = CLng(idx)
    RestaurarProtecao ws, prot
    Application.Calculation = calc
    Application.EnableEvents = True
    On Error GoTo 0
    mEstatistica.PainelMudou
End Sub

' ---------------------------------------------------------------------------
' Barra de navegacao: cada botao chama uma destas. O botao e desenhado pelo
' instalador (ux.py) em todas as telas; o nome do botao e "nav_<destino>".
' ---------------------------------------------------------------------------
Public Sub IrInicio(): Ir "Início", "A1": End Sub
Public Sub IrPainel(): Ir "Painel", "A1": End Sub
Public Sub IrAnalitos(): Ir "Analitos", "A1": End Sub
Public Sub IrLotes(): Ir "Configuração", "B18": End Sub
Public Sub IrEstatistica(): Ir "Estatística", "A1": End Sub
Public Sub IrLiberacao(): Ir "Liberação", "A1": End Sub
Public Sub IrRegistros(): Ir "Registros", "A1": End Sub
Public Sub IrEventos(): Ir "Eventos_Westgard", "A1": End Sub
Public Sub IrEQA(): Ir "EQA.CAP_Dados", "A1": End Sub

' Lancar resultado MANUAL (ADR-057): aba Digitar Resultados (tblResultados_Manuais), que entra
' na DB_CQ_FINAL pelo mesmo caminho do interfaceamento. A aba Importar, o
' frmCorrida e o frmMassa sairam.
Public Sub IrLancar()
    mIntegracao.IrDigitarResultados
End Sub

Public Sub Ir(ByVal aba As String, Optional ByVal Cel As String = "A1")
    Dim ws As Worksheet
    GarantirEventos                       ' ADR-078
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(aba)
    If ws Is Nothing Then Exit Sub
    If ws.Visible <> xlSheetVisible Then
        MsgBox "A tela '" & aba & "' nao esta disponivel para o seu perfil.", vbInformation, "QC"
        Exit Sub
    End If
    ws.Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Range(Cel).Select
End Sub

Private Function ExisteAba(ByVal aba As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(aba)
    ExisteAba = Not ws Is Nothing
End Function

' Painel -> Analitos na linha do analito em tela: editar media/DP DESTE lote.
' ADR-074: vai ao BLOCO do lote em analise, na linha do analito.
Public Sub IrParametrosDoAnalito()
    Dim an As String, idx As Variant
    an = Trim$(CStr(ThisWorkbook.Names("selAnalito").RefersToRange.Value))
    If mLotesBlocos.BlocosAtivos() Then
        mLotesBlocos.IrBlocoDoLote mLotes.LotePainel(), an
        Application.StatusBar = "Editando media/DP do lote " & mLotes.LotePainel() & _
                                " -- a gravacao e imediata e fica no historico de auditoria."
        Exit Sub
    End If
    idx = Application.Match(an, ThisWorkbook.Sheets(mLotes.AbaEspec()).Range("A4:A43"), 0)
    If IsError(idx) Then Ir "Analitos", "E4": Exit Sub
    Ir "Analitos", "E" & (3 + CLng(idx))
    Application.StatusBar = "Editando media/DP do lote " & mLotes.LotePainel() & _
                            " -- a gravacao e imediata e fica no historico de auditoria."
End Sub

' Analitos -> Painel, na celula do lote em analise (a lista de lotes).
Public Sub IrLotePainel()
    Dim c As Range
    On Error Resume Next
    Set c = ThisWorkbook.Names("loteSel").RefersToRange
    Ir "Painel", "A1"
    If Not c Is Nothing Then c.Select
    Application.StatusBar = "Escolha o lote na lista da celula selecionada."
End Sub

' ---------------------------------------------------------------------------
' NOVO LOTE -- cadastro guiado: codigo, validade, usar agora?, media/DP.
' ---------------------------------------------------------------------------
Public Sub NovoLote()
    Dim cod As String, v As String, r As String, resp As VbMsgBoxResult
    ' pela lista de macros (Alt+F8) na tela de login cadastrava o lote e trocava o lote em uso
    ' com "(sem login)" na trilha (auditoria 04/10/2026)
    If Not mSeguranca.SessaoAtiva() Then
        MsgBox "Faca login para cadastrar um lote.", vbExclamation, "Novo lote"
        Exit Sub
    End If
    cod = Trim$(InputBox("Codigo do NOVO lote de controle" & vbLf & vbLf & _
                         "Somente o nucleo do lote -- sem o prefixo 'QC-' e sem os 2 digitos " & _
                         "finais de nivel (ex.: 8975).", "Novo lote -- 1 de 3"))
    If cod = "" Then Exit Sub
    v = Trim$(InputBox("Validade do lote " & cod & " (dd/mm/aaaa) -- pode deixar em branco.", _
                       "Novo lote -- 2 de 3"))
    r = CadastrarLote(cod, v)
    If Left$(r, 2) <> "OK" Then
        MsgBox Mid$(r, InStr(r, "|") + 1), vbExclamation, "Novo lote"
        Exit Sub
    End If
    resp = MsgBox("Lote " & cod & " cadastrado." & vbLf & vbLf & _
                  "Passar a LANCAR os resultados novos neste lote agora?" & vbLf & _
                  "(Sim = lote em uso passa a ser " & cod & ")", vbYesNo + vbQuestion, "Novo lote -- 3 de 3")
    If resp = vbYes Then UsarLote cod
    If MsgBox("Cadastrar agora a MEDIA e o DP do lote " & cod & " na aba Analitos?" & vbLf & vbLf & _
              "Lote novo nasce sem media/DP: o grafico e o Westgard so passam a avaliar " & _
              "depois que eles forem digitados.", vbYesNo + vbQuestion, "Novo lote") = vbYes Then
        AnalisarLote cod
        If mLotesBlocos.BlocosAtivos() Then mLotesBlocos.IrBlocoDoLote cod Else Ir "Analitos", "E4"   ' ADR-074
        Application.StatusBar = "Digite Media/DP de cada nivel do lote " & cod & " -- grava na hora."
    End If
End Sub

' Nucleo do cadastro, sem dialogo (testavel). Devolve "OK|linha" ou "ERRO|motivo".
Public Function CadastrarLote(ByVal cod As String, ByVal validade As String) As String
    Dim ws As Worksheet, r As Long, Livre As Long, dtv As Variant, prot As Boolean, ev As Boolean
    Dim nE As Long, sE As String
    cod = Trim$(cod)
    If cod = "" Then CadastrarLote = "ERRO|Codigo vazio.": Exit Function
    Set ws = ThisWorkbook.Sheets("Configuração")
    For r = 26 To 125
        If StrComp(Trim$(CStr(ws.Cells(r, 3).Value)), cod, vbTextCompare) = 0 Then
            CadastrarLote = "ERRO|O lote " & cod & " ja esta cadastrado (linha " & r & ").": Exit Function
        End If
        ' ADR-060: ANEXA depois da ultima linha usada. A posicao do lote enderecca os
        ' blocos de Liberacao/Registros: reaproveitar um buraco herdaria os de outro lote.
        If Trim$(CStr(ws.Cells(r, 3).Value)) <> "" Then Livre = r + 1
    Next r
    If Livre = 0 Then Livre = 26
    If Livre > 125 Then CadastrarLote = "ERRO|O cadastro ja tem 100 lotes.": Exit Function
    If Trim$(validade) <> "" Then
        If Not IsDate(validade) Then CadastrarLote = "ERRO|Data invalida: " & validade & ". O lote NAO foi cadastrado.": Exit Function
        dtv = CDate(validade)
    End If
    ev = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo restaura
    prot = LiberarEscrita(ws)
    ws.Cells(Livre, 3).NumberFormat = "@"
    ws.Cells(Livre, 3).Value = cod
    If Not IsEmpty(dtv) Then
        ws.Cells(Livre, 4).Value = dtv
        ws.Cells(Livre, 4).NumberFormat = "dd/mm/yyyy"
        ws.Cells(Livre, 30).Value = dtv          ' AD: sombra da validade (ADR-060)
    End If
    ws.Cells(Livre, 5).Value = "manual em " & Format$(Date, "dd/mm/yyyy")
    ws.Cells(Livre, 7).ClearContents             ' ADR-114: lote novo chega monitorado (G e a sombra AE)
    ws.Cells(Livre, 31).ClearContents
restaura:
    nE = Err.Number: sE = Err.Description
    RestaurarProtecao ws, prot
    Application.EnableEvents = ev
    On Error GoTo 0
    If nE <> 0 Then CadastrarLote = "ERRO|" & sE: Exit Function
    On Error Resume Next
    mAuditoria.Auditar mAuditoria.CAT_CONFIG, "LOTE_CADASTRADO", "mApp", 0, Empty, "", cod, 0, "", Empty, Empty, "", _
        IIf(IsEmpty(dtv), "SEM_VALIDADE", "VALIDADE " & Format$(dtv, "dd/mm/yyyy")), "MANUAL", _
        "Lote " & cod & " cadastrado pelo botao Novo lote" & IIf(IsEmpty(dtv), "; validade pendente", "")
    mLotes.InvalidarLotes
    mLotesBlocos.SincronizarBlocos              ' ADR-074: o lote novo ganha o seu bloco na aba Analitos
    mMaterialLote.SincronizarMaterialCadastro   ' ADR-099: lote novo entra com Material vazio (padrao)
    CadastrarLote = "OK|" & Livre
End Function

' Lote EM USO (lancamentos) passa a ser este -- o mesmo caminho da Configuracao!C20.
Public Sub UsarLote(ByVal cod As String)
    Dim ws As Worksheet, prot As Boolean
    Set ws = ThisWorkbook.Sheets("Configuração")
    Application.EnableEvents = False
    prot = LiberarEscrita(ws)
    ThisWorkbook.Names("loteAtivo").RefersToRange.NumberFormat = "@"
    ThisWorkbook.Names("loteAtivo").RefersToRange.Value = cod
    RestaurarProtecao ws, prot
    Application.EnableEvents = True
    mLotes.TrocarLote
End Sub

' Lote EM ANALISE (Painel) passa a ser este -- o mesmo caminho da lista do Painel.
Public Sub AnalisarLote(ByVal cod As String)
    Dim ws As Worksheet, prot As Boolean
    Set ws = ThisWorkbook.Names("loteSel").RefersToRange.Worksheet
    Application.EnableEvents = False
    prot = LiberarEscrita(ws)
    ThisWorkbook.Names("loteSel").RefersToRange.Value = "'" & cod
    RestaurarProtecao ws, prot
    Application.EnableEvents = True
    mLotes.TrocarLoteAnalise
End Sub

' Esconde/mostra as guias de planilha junto com o "visual de sistema".
Public Sub GuiasVisiveis(ByVal mostrar As Boolean)
    Dim w As Window
    On Error Resume Next
    For Each w In ThisWorkbook.Windows
        w.DisplayWorkbookTabs = mostrar
    Next w
End Sub

Public Sub AlternarGuias()
    Dim w As Window, m As Boolean
    m = Not ActiveWindow.DisplayWorkbookTabs
    For Each w In ThisWorkbook.Windows
        w.DisplayWorkbookTabs = m
    Next w
End Sub

' ---------------------------------------------------------------------------
' TELA ATUAL -- guardar e devolver
'
' Com as guias ocultas (visual de aplicativo), terminar uma operacao noutra aba
' deixa o usuario perdido. Toda rotina de tela guarda a aba antes e devolve
' depois, inclusive no caminho de erro.
Public Function TelaAtual() As Object
    On Error Resume Next
    Set TelaAtual = ActiveSheet
End Function

Public Sub VoltarPara(ByVal ws As Object)
    On Error Resume Next
    If ws Is Nothing Then Exit Sub
    If ws.Parent Is ThisWorkbook Then
        If ws.Visible = xlSheetVisible Then
            If Not ActiveSheet Is ws Then ws.Activate
        End If
    End If
End Sub
' ---------------------------------------------------------------------------
' PERIODO DO PAINEL -- Ano + Periodo sao ATALHO para preencher De/Ate (ADR-054)
'
' O Calc filtra por filtroDe/filtroAte, e so por eles. Havia um segundo
' caminho -- quatro caixas de trimestre (qsel1..4) lidas pelo motor -- e com
' dois caminhos o usuario conseguia pedir coisas que se anulam (2o trimestre
' marcado na caixa e T1 escolhido na lista): o Painel ficava vazio sem dizer
' por que. Agora ha um caminho so.
'
' ANO AUSENTE NAO ESCREVE PERIODO NENHUM.
'
' Antes, ano vazio virava 0 e DateSerial(0, 1, 1) devolvia 01/01/2000 -- a
' regra de ano de dois digitos do VBA le 0 como 2000. O Painel filtrava um
' periodo sem dado e ficava vazio sem dizer por que. Numero plausivel e errado
' e pior que erro visivel: ninguem confere o que parece certo.
' ADR-090 (OC-0040): o usuario digitou De/Ate (G3/G4) -- o rotulo do Periodo (K4) passa a "Personalizado" e o
' Ano (K3) ao ano das datas (De e Ate no mesmo ano; so uma delas: o ano dela; anos diferentes: K3 vazio). De e Ate
' vazios = "Tudo (sem filtro)". So rotulo: o motor continua lendo G3/G4. K3/K4 sao celulas livres da aba (sem
' Unprotect: fica fora do caminho da troca de analito).
Public Function RotuloPersonalizado() As String
    RotuloPersonalizado = "Personalizado"     ' o K4 tem 74 pt: "(De/Até)" nao cabe
End Function

Public Sub PeriodoPersonalizado()
    Dim ev As Boolean, de As Variant, ate As Variant, a As Long, b As Long
    ev = Application.EnableEvents
    On Error GoTo fim
    Application.EnableEvents = False
    de = ThisWorkbook.Names("filtroDe").RefersToRange.Value
    ate = ThisWorkbook.Names("filtroAte").RefersToRange.Value
    If IsDate(de) Then a = Year(CDate(de))
    If IsDate(ate) Then b = Year(CDate(ate))
    If a = 0 And b = 0 Then
        If IsEmpty(de) And IsEmpty(ate) Then ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value = "Tudo (sem filtro)"
        GoTo fim
    End If
    ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value = RotuloPersonalizado()
    If a = 0 Then a = b
    If b = 0 Then b = a
    If a = b Then
        ThisWorkbook.Names("filtroAno").RefersToRange.Value = a
    Else
        ThisWorkbook.Names("filtroAno").RefersToRange.ClearContents
    End If
fim:
    Application.EnableEvents = ev
End Sub

' ADR-105 (emenda do ADR-090): escolher o Ano com o Periodo em "Tudo", "Personalizado" ou vazio nao fazia nada -- passa a
' "Ano inteiro". Com mes/trimestre/semestre escolhido, o Periodo fica (T1 de outro ano).
Public Sub AnoEscolhido()
    Dim v As Variant, s As String, ev As Boolean
    ev = Application.EnableEvents
    On Error GoTo fim
    v = ThisWorkbook.Names("filtroAno").RefersToRange.Value
    If Not IsNumeric(v) Or IsEmpty(v) Then Exit Sub
    If CDbl(v) < 1900 Or CDbl(v) > 2200 Then Exit Sub
    s = UCase$(Trim$(CStr(ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value)))
    If Len(s) = 0 Or Left$(s, 4) = "TUDO" Or Left$(s, 13) = "PERSONALIZADO" Then
        Application.EnableEvents = False
        ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value = "Ano inteiro"
    End If
fim:
    Application.EnableEvents = ev
End Sub

Public Function AplicarFiltroAnoMes() As String
    Dim a As Long, s As String, ev As Boolean, v As Variant
    Dim visao As String, parte As Long
    ev = Application.EnableEvents
    On Error GoTo falha
    Application.EnableEvents = False
    v = ThisWorkbook.Names("filtroAno").RefersToRange.Value
    s = Trim$(CStr(ThisWorkbook.Names("filtroPeriodo").RefersToRange.Value))
    ' ADR-090 (OC-0040): "Personalizado" = o De/Ate digitado vale como esta (nada e reescrito, nem o ano)
    If UCase$(Left$(s, 13)) = "PERSONALIZADO" Then AplicarFiltroAnoMes = "OK|0|PERSONALIZADO|0": GoTo fim
    ' IsNumeric(Empty) e VERDADEIRO em VBA: celula vazia passava por "ano valido",
    ' virava 0 e a rotina saia calada -- o usuario escolhia T1 e nada acontecia.
    a = 0
    If IsNumeric(v) Then a = CLng(Val(CStr(v)))
    If a < 1900 Or a > 2200 Then
        ' Sem ano nao da para dizer "T1" de coisa nenhuma. Assume o ano da ULTIMA
        ' corrida e ESCREVE na tela, para ficar visivel de que ano se fala.
        a = AnoDosDados()
        If a < 1900 Then AplicarFiltroAnoMes = "ERRO|0|sem ano e sem corrida no banco": GoTo fim
        ThisWorkbook.Names("filtroAno").RefersToRange.Value = a
    End If
    mPeriodo.VisaoDoRotulo s, visao, parte
    If visao = "TUDO" Then
        ' sem janela: o Painel mostra o historico inteiro, de todos os anos
        ThisWorkbook.Names("filtroDe").RefersToRange.ClearContents
        ThisWorkbook.Names("filtroAte").RefersToRange.ClearContents
        AplicarFiltroAnoMes = "OK|" & a & "|TUDO|0"
        GoTo fim
    End If
    ThisWorkbook.Names("filtroDe").RefersToRange.Value = mPeriodo.PeriodoInicio(visao, a, parte)
    ThisWorkbook.Names("filtroAte").RefersToRange.Value = mPeriodo.PeriodoFim(visao, a, parte)
    AplicarFiltroAnoMes = "OK|" & a & "|" & visao & "|" & parte
fim:
    Application.EnableEvents = ev
    Exit Function
falha:
    ' ADR-053: falha vira mensagem, nao silencio.
    AplicarFiltroAnoMes = "ERRO|" & Err.Number & "|" & Err.Description
    Application.EnableEvents = ev
End Function

Private Function AnoDosDados() As Long
    Dim mx As Variant
    On Error Resume Next
    mx = mDados.UltimaDataCQ()           ' ADR-057: a fonte oficial (tblCQ_Final)
    If IsNumeric(mx) Then
        If mx > 0 Then AnoDosDados = Year(CDate(mx))
    End If
    If AnoDosDados = 0 Then AnoDosDados = Year(Date)
End Function


