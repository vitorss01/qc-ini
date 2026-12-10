Attribute VB_Name = "mUsuariosCentral"
Option Explicit
' ============================================================================
'  mUsuariosCentral -- profissionais registrados (ADR-113; substitui a copia por ACE do ADR-084)
'
'  Fonte unica: QC_INI_cadastrar usuarios.xlsm, tabela tb_registro_usuarios
'  (A FUNCIONARIOS, B LOGIN, C CARGO, D SENHA_HASH, E ASSINATURA = imagem dentro da celula, F CONSELHO, G SITUACAO).
'  O botao ATUALIZAR PROFISSIONAIS (aba "Profissionais Registrados" e tela de login):
'    1. copia o arquivo central para a pasta temporaria (o administrador pode estar com ele aberto);
'    2. grava o caminho da copia em Cfg_Integracao USUARIOS_LEITURA e atualiza a consulta Power Query PROFISSIONAIS,
'       carregada na tabela tblProfissionais (mesmas colunas, nomes fixos);
'    3. abre a copia so para leitura, sem macros, e cola a imagem da coluna E de cada login na coluna ASSINATURA
'       (o Power Query nao traz imagem);
'    4. apaga a copia; registra no Audit_Log.
'  Login (mSeguranca.DoLogin) e assinatura (Liberacao, Registros) consultam so esta tabela: nao ha mais usuario local.
'  Falha (arquivo ausente, layout errado, Power Query): a tabela anterior FICA (ninguem perde o acesso em silencio).
'  Login repetido na tabela nao entra (ambiguo). O hash ja vem pronto do central (mSenha, PBKDF2); a senha nunca
'  passa por aqui.
'  Caminho do central: Cfg_Integracao CAMINHO_USUARIOS. Vazio = a mesma pasta do QC.
' ============================================================================
Public Const ABA As String = "Profissionais Registrados"
Public Const TABELA_PROF As String = "tblProfissionais"
Public Const CONSULTA As String = "PROFISSIONAIS"
Public Const ARQUIVO_PADRAO As String = "QC_INI_cadastrar usuários.xlsm"
Public Const TITULO As String = "PROFISSIONAIS REGISTRADOS NO GERENCIAMENTO DE DADOS DE CONTROLE DE QUALIDADE"
Private Const TABELA_CENTRAL As String = "tb_registro_usuários"
' colunas da tblProfissionais (as do central, na mesma ordem)
Public Const UC_NOME As Long = 1
Public Const UC_LOGIN As Long = 2
Public Const UC_CARGO As Long = 3
Public Const UC_HASH As Long = 4
Public Const UC_ASSIN As Long = 5
Public Const UC_CONSELHO As Long = 6
Public Const UC_SITUACAO As Long = 7

' Papel do QC (ADM / ANALISTA / TECNICO) pelo CARGO do cadastro central; "" = cargo sem acesso ao QC.
Public Function PapelDoCargo(ByVal cargo As String) As String
    Dim c As String
    c = UCase$(Trim$(cargo))
    If c = "ADM" Or c = "ADMIN" Or c = "ADMINISTRADOR" Or Left$(c, 6) = "ADMIN " Then
        PapelDoCargo = "ADM"
    ElseIf Left$(c, 8) = "ANALISTA" Then
        PapelDoCargo = "ANALISTA"
    ElseIf Left$(c, 7) = "TÉCNICO" Or Left$(c, 7) = "TECNICO" Then
        PapelDoCargo = "TÉCNICO"
    End If
End Function

' Caminho do cadastro central ("" = nao ha como saber: chave vazia e o QC aberto de um endereco https).
Public Function Caminho() As String
    Dim c As String
    On Error Resume Next
    c = Trim$(mIntegracao.Cfg("CAMINHO_USUARIOS"))
    On Error GoTo 0
    If Len(c) = 0 Then
        If LCase$(Left$(ThisWorkbook.Path, 4)) = "http" Then Exit Function
        c = ThisWorkbook.Path & "\" & ARQUIVO_PADRAO
    End If
    Caminho = c
End Function

Public Function Tabela() As ListObject
    On Error Resume Next
    Set Tabela = ThisWorkbook.Worksheets(ABA).ListObjects(TABELA_PROF)
End Function

' Le o central (Power Query + imagens). "OK|<profissionais>|<imagens>|<logins repetidos>" ou "ERRO|<motivo>".
Public Function AtualizarProfissionais() As String
    Dim cam As String, copia As String, lo As ListObject, ws As Worksheet, prot As Boolean, ev As Boolean
    Dim su As Boolean, sec As Long, wbC As Workbook, loC As ListObject, wsC As Worksheet, i As Long, j As Long
    Dim lg As String, nImg As Long, d As Object, rep As String, n As Long, msg As String, fso As Object
    Dim alertas As Boolean
    On Error GoTo falha
    cam = Caminho()
    If Len(cam) = 0 Then AtualizarProfissionais = Falhou("Cfg_Integracao CAMINHO_USUARIOS vazio e o QC aberto de um " & _
        "endereco da web: informe o caminho do " & ARQUIVO_PADRAO): Exit Function
    If Len(Dir$(cam)) = 0 Then AtualizarProfissionais = Falhou("cadastro central nao encontrado: " & cam): Exit Function
    Set lo = Tabela()
    If lo Is Nothing Then AtualizarProfissionais = Falhou("tabela " & TABELA_PROF & " ausente (instalar ADR-113)"): Exit Function
    Set ws = lo.Parent
    Set fso = CreateObject("Scripting.FileSystemObject")
    copia = Environ$("TEMP") & "\qcini_profissionais_leitura.xlsm"
    fso.CopyFile cam, copia, True
    GravarCfg "USUARIOS_LEITURA", copia
    ev = Application.EnableEvents: su = Application.ScreenUpdating: alertas = Application.DisplayAlerts
    Application.EnableEvents = False: Application.ScreenUpdating = False: Application.DisplayAlerts = False
    prot = mSeguranca.LiberarEscrita(ws)
    lo.QueryTable.BackgroundQuery = False
    lo.QueryTable.Refresh False
    ' imagens da coluna E (o Power Query nao as traz)
    sec = Application.AutomationSecurity
    Application.AutomationSecurity = 3                      ' msoAutomationSecurityForceDisable: nenhuma macro do central
    Set wbC = Workbooks.Open(Filename:=copia, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Application.AutomationSecurity = sec
    For Each wsC In wbC.Worksheets
        For Each loC In wsC.ListObjects
            If loC.Name = TABELA_CENTRAL Then Exit For
        Next loC
        If Not loC Is Nothing Then Exit For
    Next wsC
    If Not loC Is Nothing And Not lo.DataBodyRange Is Nothing Then
        If Not loC.DataBodyRange Is Nothing Then
            For i = 1 To loC.ListRows.Count
                lg = UCase$(Trim$(CStr(Nz(loC.DataBodyRange.Cells(i, 2).Value))))
                If Len(lg) > 0 And Not CelulaVazia(loC.DataBodyRange.Cells(i, 5)) Then
                    For j = 1 To lo.ListRows.Count
                        If UCase$(Trim$(CStr(Nz(lo.DataBodyRange.Cells(j, UC_LOGIN).Value)))) = lg Then
                            loC.DataBodyRange.Cells(i, 5).Copy lo.DataBodyRange.Cells(j, UC_ASSIN)
                            nImg = nImg + 1
                            Exit For
                        End If
                    Next j
                End If
            Next i
        End If
    End If
    Application.CutCopyMode = False
    wbC.Close SaveChanges:=False
    Set wbC = Nothing
    If Len(Dir$(copia)) > 0 Then Kill copia

    ' logins repetidos: ficam na tabela (o administrador ve) mas nao entram (Buscar)
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = 1
    If Not lo.DataBodyRange Is Nothing Then
        n = lo.ListRows.Count
        For j = 1 To n
            lg = Trim$(CStr(Nz(lo.DataBodyRange.Cells(j, UC_LOGIN).Value)))
            If d.Exists(lg) Then
                If InStr(1, rep, "|" & lg & "|", vbTextCompare) = 0 Then rep = rep & "|" & lg & "|"
            Else
                d.Add lg, j
            End If
        Next j
        lo.DataBodyRange.Rows.RowHeight = 42
        lo.DataBodyRange.Locked = True                    ' a copia da assinatura traz o Locked=False da coluna E do central
        lo.ListColumns(UC_HASH).DataBodyRange.NumberFormat = "@"
        lo.ListColumns(UC_HASH).DataBodyRange.FormulaHidden = True     ' nem pela barra de formulas (aba protegida)
    End If
    ' (IIf avalia os dois lados: o Mid$ de rep vazio seria erro -- por isso o If)
    If Len(rep) > 0 Then rep = Replace(Mid$(rep, 2, Len(rep) - 2), "||", ", ")
    msg = "Origem: " & cam & "  ·  atualizado em " & Format$(Now, "dd/mm/yyyy hh:nn") & "  ·  " & n & _
          " profissional(is), " & nImg & " assinatura(s)"
    If Len(rep) > 0 Then msg = msg & "  ·  " & ChrW(9888) & " login repetido sem acesso: " & rep
    ws.Range("A2").Value = msg
    mSeguranca.RestaurarProtecao ws, prot
    Application.EnableEvents = ev: Application.ScreenUpdating = su: Application.DisplayAlerts = alertas
    msg = n & " profissional(is), " & nImg & " assinatura(s)"
    If Len(rep) > 0 Then msg = msg & "; login repetido sem acesso: " & rep
    Auditar "PROFISSIONAIS_ATUALIZADOS", msg & " | origem: " & cam
    AtualizarProfissionais = "OK|" & n & "|" & nImg & "|" & rep
    Exit Function
falha:
    msg = Err.Description
    Resume limpa                                          ' sai do tratador: erro dentro dele nao seria tratado
limpa:
    On Error Resume Next
    Application.AutomationSecurity = sec
    If Not wbC Is Nothing Then wbC.Close SaveChanges:=False
    Application.CutCopyMode = False
    If Len(copia) > 0 Then If Len(Dir$(copia)) > 0 Then Kill copia
    If Not ws Is Nothing Then mSeguranca.RestaurarProtecao ws, prot
    Application.EnableEvents = True: Application.ScreenUpdating = True: Application.DisplayAlerts = True
    AtualizarProfissionais = Falhou("nao foi possivel atualizar (" & msg & ") -- a tabela anterior foi mantida")
End Function

' Botao ATUALIZAR PROFISSIONAIS (aba Profissionais Registrados e tela de login: quem acabou de ser cadastrado ou de
' trocar a senha atualiza antes de entrar). So le o central; nao exige sessao.
Public Sub BotaoAtualizarProfissionais()
    Dim r As String, p As Variant
    Application.Cursor = xlWait
    Application.StatusBar = "Atualizando os profissionais registrados..."
    r = AtualizarProfissionais()
    Application.StatusBar = False
    Application.Cursor = xlDefault
    If Left$(r, 3) = "OK|" Then
        p = Split(r, "|")
        MsgBox "Profissionais registrados atualizados." & vbCrLf & vbCrLf & _
               p(1) & " profissional(is), " & p(2) & " assinatura(s)." & _
               IIf(Len(p(3)) > 0, vbCrLf & vbCrLf & "Login repetido no cadastro central (sem acesso até corrigir): " & p(3), ""), _
               vbInformation, "Profissionais registrados"
    Else
        MsgBox Mid$(r, 6), vbExclamation, "Profissionais registrados"
    End If
End Sub

' Dados de um login na tblProfissionais. False = nao esta (ou esta repetido: ambiguo). assinatura = "SIM" se a
' linha tem imagem/conteudo na coluna ASSINATURA. login volta com a grafia do cadastro.
Public Function Buscar(ByRef login As String, ByRef nome As String, ByRef cargo As String, ByRef papel As String, _
                       ByRef hash As String, ByRef assinatura As String, ByRef conselho As String, _
                       ByRef situacao As String) As Boolean
    Dim j As Long
    j = LinhaDoLogin(login)
    If j = 0 Then Exit Function
    With Tabela().DataBodyRange
        login = Trim$(CStr(Nz(.Cells(j, UC_LOGIN).Value)))
        nome = Trim$(CStr(Nz(.Cells(j, UC_NOME).Value)))
        cargo = Trim$(CStr(Nz(.Cells(j, UC_CARGO).Value)))
        papel = PapelDoCargo(cargo)
        hash = Trim$(CStr(Nz(.Cells(j, UC_HASH).Value)))
        assinatura = IIf(CelulaVazia(.Cells(j, UC_ASSIN)), "", "SIM")
        conselho = Trim$(CStr(Nz(.Cells(j, UC_CONSELHO).Value)))
        If conselho = "-" Then conselho = ""
        situacao = UCase$(Trim$(CStr(Nz(.Cells(j, UC_SITUACAO).Value))))
        If Len(situacao) = 0 Then situacao = "ATIVO"
    End With
    Buscar = True
End Function

' Celula com a assinatura (imagem) do login; Nothing = sem imagem ou login ausente/repetido.
Public Function CelulaAssinatura(ByVal login As String) As Range
    Dim j As Long
    j = LinhaDoLogin(login)
    If j = 0 Then Exit Function
    If Not CelulaVazia(Tabela().DataBodyRange.Cells(j, UC_ASSIN)) Then Set CelulaAssinatura = Tabela().DataBodyRange.Cells(j, UC_ASSIN)
End Function

' Linha (1..n) do login na tabela, sem diferenciar maiusculas; 0 = ausente ou repetido.
Private Function LinhaDoLogin(ByVal login As String) As Long
    Dim lo As ListObject, v As Variant, i As Long, achou As Long
    On Error GoTo sai
    login = UCase$(Trim$(login))
    If Len(login) = 0 Then Exit Function
    Set lo = Tabela()
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    v = lo.ListColumns(UC_LOGIN).DataBodyRange.Value
    If Not IsArray(v) Then
        If UCase$(Trim$(CStr(Nz(v)))) = login Then LinhaDoLogin = 1
        Exit Function
    End If
    For i = 1 To UBound(v, 1)
        If UCase$(Trim$(CStr(Nz(v(i, 1))))) = login Then
            If achou > 0 Then Exit Function              ' repetido: ambiguo, ninguem entra por ele
            achou = i
        End If
    Next i
    LinhaDoLogin = achou
sai:
End Function

Public Function UltimaAtualizacao() As String
    On Error Resume Next
    UltimaAtualizacao = CStr(ThisWorkbook.Worksheets(ABA).Range("A2").Value)
End Function

' ---------------------------------------------------------------- apoio
Private Function CelulaVazia(ByVal c As Range) As Boolean
    Dim rich As Boolean, o As Object
    On Error Resume Next
    Set o = c
    rich = o.HasRichDataType                         ' imagem dentro da celula (o valor e um erro #VALOR!); tardio: Excel antigo nao tem
    On Error GoTo 0
    If rich Then Exit Function
    If IsError(c.Value) Then Exit Function
    CelulaVazia = (Len(Trim$(CStr(c.Value))) = 0)
End Function

Private Sub GravarCfg(ByVal chave As String, ByVal valor As String)
    Dim lo As ListObject, i As Long, prot As Boolean, lr As ListRow
    Set lo = ThisWorkbook.Worksheets("Cfg_Integracao").ListObjects("tblConfigIntegracao")
    prot = mSeguranca.LiberarEscrita(lo.Parent)
    For i = 1 To lo.ListRows.Count
        If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(i, 1).Value))) = UCase$(chave) Then
            lo.DataBodyRange.Cells(i, 2).Value = valor
            mSeguranca.RestaurarProtecao lo.Parent, prot
            Exit Sub
        End If
    Next i
    Set lr = lo.ListRows.Add
    lr.Range.Cells(1, 1).Value = chave
    lr.Range.Cells(1, 2).Value = valor
    mSeguranca.RestaurarProtecao lo.Parent, prot
End Sub

Private Function Nz(ByVal x As Variant) As Variant
    If IsNull(x) Or IsError(x) Or IsEmpty(x) Then Nz = "" Else Nz = x
End Function

Private Function Falhou(ByVal msg As String) As String
    Falhou = "ERRO|" & msg
    Auditar "PROFISSIONAIS_INDISPONIVEL", msg
End Function

Private Sub Auditar(ByVal acao As String, ByVal detalhe As String)
    On Error Resume Next
    mAuditoria.Auditar mAuditoria.CAT_SEG, acao, "mUsuariosCentral", 0, Empty, "", "", 0, "", Empty, Empty, _
                       "", "", "", detalhe
End Sub
