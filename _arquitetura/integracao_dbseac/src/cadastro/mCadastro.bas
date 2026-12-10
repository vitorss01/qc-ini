Attribute VB_Name = "mCadastro"
Option Explicit
' ============================================================================
'  mCadastro -- cadastro central de profissionais do QC_INI (ADR-084)
'  Arquivo: QC_INI_cadastrar usuarios.xlsm, aba REGISTRO_DE_USUARIOS,
'  tabela tb_registro_usuarios (ordem fixa, lida por posicao pelos QCs):
'    A FUNCIONARIOS | B LOGIN | C CARGO | D SENHA_HASH | E ASSINATURA |
'    F CONSELHO OU MAT. | G SITUACAO
'
'  - D guarda so o hash PBKDF2-SHA256 com salt (mSenha). Senha nunca vai para
'    celula, log ou mensagem; os campos de senha do formulario sao limpos.
'  - E comeca VAZIA: o administrador escreve depois o nome do arquivo da imagem
'    (ex.: joao.silva.png) que esta na pasta "assinaturas" ao lado deste
'    arquivo (ou o caminho completo). Os QCs carregam a imagem dali.
'  - G = ATIVO / INATIVO. Inativar nao apaga a linha: as liberacoes passadas
'    continuam identificadas (o QC guardou o texto da identidade na hora).
'  - Toda gravacao exige o login e a senha de um ADMIN ativo com senha. Primeiro
'    acesso (nenhum ADMIN com senha): so a linha de um ADMIN pode receber a
'    primeira senha, informada por ele mesmo (login do administrador = o da linha).
'  - Trilha na aba LOG_CADASTRO (data, usuario do Windows, administrador, acao,
'    login alvo, detalhe) -- sem senha nem hash.
'  Arquivo de Excel nao e fronteira de seguranca: o controle de acesso real e a
'  permissao da pasta onde este arquivo fica (so administradores gravam).
' ============================================================================
Public Const ABA As String = "REGISTRO_DE_USUÁRIOS"
Public Const TABELA As String = "tb_registro_usuários"
Private Const ABA_LOG As String = "LOG_CADASTRO"
Private Const C_NOME As Long = 1
Private Const C_LOGIN As Long = 2
Private Const C_CARGO As Long = 3
Private Const C_HASH As Long = 4
Private Const C_ASSIN As Long = 5
Private Const C_CONS As Long = 6
Private Const C_SIT As Long = 7
Public Const CARGO_ADMIN As String = "ADMIN"
Private Const SENHA_MIN As Long = 8
Private Const SO_LEITURA As String = "O arquivo está aberto SOMENTE LEITURA (outra pessoa com ele aberto, ou aberto pelo navegador): nada foi gravado. Feche e abra o arquivo pela pasta, no Excel."
Private Const SENHA_ABAS As String = "__SENHA_ABAS__"   ' trocada pela senha das abas so na instalacao
Private mAdmLiberado As String        ' ADR-113: ADMIN que liberou a redefinicao (so na memoria)

Public Function Cargos() As Variant
    Cargos = Array(CARGO_ADMIN, "Analista de Laboratório", "Técnico de Laboratório")
End Function

Public Sub AbrirCadastro()
    Dim f As Object
    Set f = VBA.UserForms.Add("frmCadastroUsuario")
    f.Show
    Unload f
End Sub

' Nucleo sem dialogo (o formulario e o QA chamam este). Login novo = inclui; login existente = redefine a senha e
' atualiza nome/cargo/conselho informados. Devolve "OK|CRIADO|<linha>", "OK|ATUALIZADO|<linha>" ou "ERRO|<motivo>".
Public Function CadastrarOuRedefinir(ByVal nome As String, ByVal login As String, ByVal cargo As String, _
                                     ByVal senha As String, ByVal confirmacao As String, ByVal conselho As String, _
                                     ByVal admLogin As String, ByVal admSenha As String) As String
    Dim lo As ListObject, r As Long, novo As Boolean, recusa As String, autor As String, lr As ListRow, sE As String
    Dim cargoAlvo As String, novoHash As String
    On Error GoTo falha
    nome = Trim$(nome): login = Trim$(login): cargo = CargoValido(cargo): conselho = Trim$(conselho)
    Set lo = TabelaUsuarios()
    r = LinhaDoLogin(lo, login)
    novo = (r = 0)
    If novo Then cargoAlvo = cargo Else cargoAlvo = CStr(lo.DataBodyRange.Cells(r, C_CARGO).Value)
    If Len(login) = 0 Then
        recusa = "Informe o login."
    ElseIf InStr(login, " ") > 0 Or InStr(login, "|") > 0 Then
        recusa = "O login não pode ter espaço nem '|'."
    ElseIf novo And Len(nome) = 0 Then
        recusa = "Informe o nome completo."
    ElseIf novo And Len(cargo) = 0 Then
        recusa = "Escolha o cargo na lista."
    ElseIf Len(senha) = 0 Then
        recusa = "Informe a senha."
    ElseIf senha <> confirmacao Then
        recusa = "A senha e a confirmação não são iguais."
    ElseIf Not SenhaForte(senha) Then
        recusa = "A senha precisa de pelo menos " & SENHA_MIN & " caracteres, com letras e números."
    ElseIf ThisWorkbook.ReadOnly Then
        recusa = SO_LEITURA                                         ' antes de gravar: nada muda na memoria
    Else
        recusa = Autorizar(lo, admLogin, admSenha, login, cargoAlvo, autor)
    End If
    If Len(recusa) = 0 Then novoHash = mSenha.GerarHashSenha(senha)     ' a senha so existe ate aqui
    senha = "": confirmacao = "": admSenha = ""
    If Len(recusa) > 0 Then
        RegistrarLog autor, "RECUSADO", login, recusa
        CadastrarOuRedefinir = "ERRO|" & recusa
        Exit Function
    End If
    Destravar
    If novo Then
        Set lr = lo.ListRows.Add
        r = lr.Index
        lo.DataBodyRange.Cells(r, C_NOME).Value = nome
        lo.DataBodyRange.Cells(r, C_LOGIN).Value = login
        lo.DataBodyRange.Cells(r, C_CARGO).Value = cargo
        lo.DataBodyRange.Cells(r, C_ASSIN).Value = ""             ' a imagem e cadastrada depois pelo administrador
        lo.DataBodyRange.Cells(r, C_CONS).Value = conselho
        lo.DataBodyRange.Cells(r, C_SIT).Value = "ATIVO"
    Else
        If Len(nome) > 0 Then lo.DataBodyRange.Cells(r, C_NOME).Value = nome
        If Len(cargo) > 0 Then lo.DataBodyRange.Cells(r, C_CARGO).Value = cargo
        If Len(conselho) > 0 Then lo.DataBodyRange.Cells(r, C_CONS).Value = conselho
        If Len(Trim$(CStr(lo.DataBodyRange.Cells(r, C_SIT).Value))) = 0 Then lo.DataBodyRange.Cells(r, C_SIT).Value = "ATIVO"
    End If
    lo.DataBodyRange.Cells(r, C_HASH).NumberFormat = "@"
    lo.DataBodyRange.Cells(r, C_HASH).Value = novoHash
    RegistrarLog autor, IIf(novo, "USUARIO_CRIADO", "SENHA_REDEFINIDA"), login, _
                 "cargo: " & lo.DataBodyRange.Cells(r, C_CARGO).Value & " | linha " & r
    sE = SalvarCadastro()                                           ' ADR-113: grava no disco na hora
    If Len(sE) > 0 Then CadastrarOuRedefinir = "ERRO|" & sE: Exit Function
    CadastrarOuRedefinir = "OK|" & IIf(novo, "CRIADO", "ATUALIZADO") & "|" & r
    Exit Function
falha:
    sE = Err.Description
    Reproteger
    CadastrarOuRedefinir = "ERRO|Não foi possível gravar (detalhe: " & sE & ")"
End Function

' Situacao ATIVO / INATIVO de um login (a linha e o historico ficam). "OK|<situacao>" ou "ERRO|<motivo>".
Public Function DefinirSituacao(ByVal login As String, ByVal ativo As Boolean, ByVal admLogin As String, _
                                ByVal admSenha As String) As String
    Dim lo As ListObject, r As Long, recusa As String, autor As String
    On Error GoTo falha
    Set lo = TabelaUsuarios()
    r = LinhaDoLogin(lo, Trim$(login))
    If r = 0 Then DefinirSituacao = "ERRO|Login não encontrado.": Exit Function
    recusa = Autorizar(lo, admLogin, admSenha, "", "", autor)
    If Len(recusa) = 0 And Not ativo And UCase$(Trim$(login)) = UCase$(Trim$(admLogin)) Then
        recusa = "O administrador não pode inativar a si mesmo."
    End If
    If Len(recusa) = 0 And ThisWorkbook.ReadOnly Then recusa = SO_LEITURA
    admSenha = ""
    If Len(recusa) > 0 Then
        RegistrarLog autor, "RECUSADO", login, recusa
        DefinirSituacao = "ERRO|" & recusa
        Exit Function
    End If
    Destravar
    lo.DataBodyRange.Cells(r, C_SIT).Value = IIf(ativo, "ATIVO", "INATIVO")
    RegistrarLog autor, IIf(ativo, "USUARIO_REATIVADO", "USUARIO_INATIVADO"), lo.DataBodyRange.Cells(r, C_LOGIN).Value, ""
    recusa = SalvarCadastro()                                       ' ADR-113: grava no disco na hora
    If Len(recusa) > 0 Then DefinirSituacao = "ERRO|" & recusa: Exit Function
    DefinirSituacao = "OK|" & IIf(ativo, "ATIVO", "INATIVO")
    Exit Function
falha:
    Reproteger
    DefinirSituacao = "ERRO|Não foi possível gravar (detalhe: " & Err.Description & ")"
End Function

' ---------------------------------------------------------------- ADR-113: redefinicao liberada pelo ADMIN
' O ADMIN entra uma vez (DESBLOQUEAR) e a redefinicao fica liberada ate BLOQUEAR ou o arquivo fechar (a liberacao
' so existe na memoria do VBA: nunca e gravada). Liberado, cada profissional digita o proprio login e a senha nova
' duas vezes -- sem a senha antiga. Linha ADMIN nao e redefinida por aqui (o ADMIN troca a dele no CADASTRAR).
' Primeiro acesso (nenhum ADMIN com senha): o proprio ADMIN define a senha dele no DESBLOQUEAR (senha + confirmar).
Public Function RedefinicaoLiberada() As Boolean
    RedefinicaoLiberada = (Len(mAdmLiberado) > 0)
End Function

Public Function AdminQueLiberou() As String
    AdminQueLiberou = mAdmLiberado
End Function

' "OK|<login>" (liberado), "OK|PRIMEIRO|<login>" (senha do ADMIN definida e liberado) ou "ERRO|<motivo>".
Public Function DesbloquearAdm(ByVal admLogin As String, ByVal admSenha As String, _
                               Optional ByVal confirmacao As String = "") As String
    Dim lo As ListObject, r As Long, h As String, recusa As String, primeiro As Boolean, lg As String
    On Error GoTo falha
    admLogin = Trim$(admLogin)
    Set lo = TabelaUsuarios()
    r = LinhaDoLogin(lo, admLogin)
    If r = 0 Then
        recusa = "Administrador ou senha inválidos."
    ElseIf UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_CARGO).Value))) <> CARGO_ADMIN Then
        recusa = "Só um ADMIN pode liberar a redefinição de senha."
    ElseIf UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_SIT).Value))) = "INATIVO" Then
        recusa = "Administrador inativo."
    ElseIf Len(admSenha) = 0 Then
        recusa = "Informe a senha do administrador."
    Else
        lg = CStr(lo.DataBodyRange.Cells(r, C_LOGIN).Value)
        h = Trim$(CStr(lo.DataBodyRange.Cells(r, C_HASH).Value))
        If mSenha.EhHashPbkdf2(h) Then
            If Not mSenha.VerificarSenha(admSenha, h) Then recusa = "Administrador ou senha inválidos."
        ElseIf ExisteAdminComSenha(lo) Then
            recusa = "Administrador ou senha inválidos."
        ElseIf Len(confirmacao) = 0 Then
            recusa = "Primeiro acesso: o ADMIN ainda não tem senha. Digite a senha que deseja usar também em " & _
                     "'Confirmar' (só no primeiro acesso)."
        ElseIf admSenha <> confirmacao Then
            recusa = "A senha e a confirmação não são iguais."
        ElseIf Not SenhaForte(admSenha) Then
            recusa = "A senha precisa de pelo menos " & SENHA_MIN & " caracteres, com letras e números."
        ElseIf ThisWorkbook.ReadOnly Then
            recusa = SO_LEITURA
        Else
            Destravar
            lo.DataBodyRange.Cells(r, C_HASH).NumberFormat = "@"
            lo.DataBodyRange.Cells(r, C_HASH).Value = mSenha.GerarHashSenha(admSenha)
            primeiro = True
            RegistrarLog lg & " (primeiro acesso)", "SENHA_ADMIN_DEFINIDA", lg, "linha " & r
            recusa = SalvarCadastro()
        End If
    End If
    admSenha = "": confirmacao = ""
    If Len(recusa) > 0 Then
        RegistrarLog admLogin, "DESBLOQUEIO_RECUSADO", admLogin, recusa
        DesbloquearAdm = "ERRO|" & recusa
        Exit Function
    End If
    mAdmLiberado = lg
    Destravar                                  ' ADMIN logado: aba livre (colar assinaturas) ate BLOQUEAR
    RegistrarLog lg, "REDEFINICAO_LIBERADA", "", "redefinicao de senha liberada ate BLOQUEAR ou fechar o arquivo"
    DesbloquearAdm = "OK|" & IIf(primeiro, "PRIMEIRO|", "") & lg
    Exit Function
falha:
    Reproteger
    DesbloquearAdm = "ERRO|Não foi possível liberar (detalhe: " & Err.Description & ")"
End Function

Public Sub Bloquear()
    If Len(mAdmLiberado) > 0 Then RegistrarLog mAdmLiberado, "REDEFINICAO_BLOQUEADA", "", ""
    mAdmLiberado = ""
    Reproteger
End Sub

' Senha nova de um profissional, sem a antiga, so com a redefinicao liberada. "OK|<login>" ou "ERRO|<motivo>".
Public Function RedefinirSenhaLiberada(ByVal login As String, ByVal senha As String, ByVal confirmacao As String) As String
    Dim lo As ListObject, r As Long, recusa As String, novoHash As String, lg As String
    On Error GoTo falha
    login = Trim$(login)
    Set lo = TabelaUsuarios()
    r = LinhaDoLogin(lo, login)
    If ThisWorkbook.ReadOnly Then
        recusa = SO_LEITURA
    ElseIf Len(mAdmLiberado) = 0 Then
        recusa = "Função bloqueada: o administrador precisa clicar em 'ADM: LIBERAR REDEFINIÇÃO' e entrar com o login e a senha dele."
    ElseIf Not AdminAindaValido(lo) Then
        recusa = "O administrador que liberou não está mais ativo. Função bloqueada."
        mAdmLiberado = ""
        Reproteger
    ElseIf Len(login) = 0 Then
        recusa = "Informe o seu login."
    ElseIf r = 0 Then
        recusa = "Login não encontrado no cadastro. Confira com o administrador."
    ElseIf UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_CARGO).Value))) = CARGO_ADMIN Then
        recusa = "A senha do ADMIN não é redefinida por aqui: use CADASTRAR / REDEFINIR SENHA."
    ElseIf UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_SIT).Value))) = "INATIVO" Then
        recusa = "Login inativo. Procure o administrador."
    ElseIf Len(senha) = 0 Then
        recusa = "Informe a senha nova."
    ElseIf senha <> confirmacao Then
        recusa = "A senha e a confirmação não são iguais."
    ElseIf Not SenhaForte(senha) Then
        recusa = "A senha precisa de pelo menos " & SENHA_MIN & " caracteres, com letras e números."
    End If
    If Len(recusa) = 0 Then novoHash = mSenha.GerarHashSenha(senha)
    senha = "": confirmacao = ""
    If Len(recusa) > 0 Then
        RegistrarLog mAdmLiberado, "RECUSADO", login, recusa
        RedefinirSenhaLiberada = "ERRO|" & recusa
        Exit Function
    End If
    lg = CStr(lo.DataBodyRange.Cells(r, C_LOGIN).Value)
    Destravar
    lo.DataBodyRange.Cells(r, C_HASH).NumberFormat = "@"
    lo.DataBodyRange.Cells(r, C_HASH).Value = novoHash
    RegistrarLog mAdmLiberado & " (liberou)", "SENHA_REDEFINIDA_PELO_PROFISSIONAL", lg, "linha " & r
    recusa = SalvarCadastro()
    If Len(recusa) > 0 Then RedefinirSenhaLiberada = "ERRO|" & recusa: Exit Function
    RedefinirSenhaLiberada = "OK|" & lg
    Exit Function
falha:
    Reproteger
    RedefinirSenhaLiberada = "ERRO|Não foi possível gravar (detalhe: " & Err.Description & ")"
End Function

' ADR-113: o cadastro e salvo no disco logo depois de gravar uma senha/situacao -- antes, sem salvar o arquivo, a senha
' nova se perdia ao fechar. "" = salvo; senao o motivo.
Private Function SalvarCadastro() As String
    On Error GoTo falha
    If ThisWorkbook.ReadOnly Then SalvarCadastro = SO_LEITURA: Reproteger: Exit Function
    ProtegerCadastro                           ' o arquivo vai para o disco sempre protegido
    ThisWorkbook.Save
    Reproteger                                 ' ADMIN ainda logado: aba volta a ficar livre
    Exit Function
falha:
    Reproteger
    SalvarCadastro = "A alteração foi feita, mas o arquivo NÃO foi salvo (" & Err.Description & "). Salve o arquivo (Ctrl+B) antes de fechar."
End Function

Private Function AdminAindaValido(ByVal lo As ListObject) As Boolean
    Dim r As Long
    r = LinhaDoLogin(lo, mAdmLiberado)
    If r = 0 Then Exit Function
    If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_CARGO).Value))) <> CARGO_ADMIN Then Exit Function
    If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_SIT).Value))) = "INATIVO" Then Exit Function
    AdminAindaValido = True
End Function

' botoes da aba
Public Sub AbrirDesbloqueio()
    Dim f As Object
    Set f = VBA.UserForms.Add("frmAdmDesbloquear")
    f.Show
    Unload f
End Sub

Public Sub AbrirRedefinir()
    Dim f As Object
    If Not RedefinicaoLiberada() Then
        MsgBox "Função bloqueada." & vbCrLf & vbCrLf & "O administrador precisa clicar em 'ADM: LIBERAR REDEFINIÇÃO' " & _
               "e entrar com o login e a senha dele.", vbExclamation, "Redefinir senha"
        Exit Sub
    End If
    Set f = VBA.UserForms.Add("frmRedefinirSenha")
    f.Show
    Unload f
End Sub

Public Sub BloquearRedefinicao()
    Dim era As Boolean
    era = RedefinicaoLiberada()
    Bloquear
    MsgBox IIf(era, "Redefinição de senha BLOQUEADA.", "A redefinição de senha já estava bloqueada."), _
           vbInformation, "Redefinir senha"
End Sub

' ---------------------------------------------------------------- regras
' "" = autorizado (autor = login do ADMIN que autorizou). Primeiro acesso: nenhum ADMIN com senha -> so a 1a senha de
' uma linha ADMIN, pelo proprio (admLogin = loginAlvo).
Private Function Autorizar(ByVal lo As ListObject, ByVal admLogin As String, ByVal admSenha As String, _
                           ByVal loginAlvo As String, ByVal cargoAlvo As String, ByRef autor As String) As String
    Dim r As Long, h As String
    autor = Trim$(admLogin)
    If Not ExisteAdminComSenha(lo) Then
        If Len(loginAlvo) > 0 And UCase$(cargoAlvo) = CARGO_ADMIN And UCase$(Trim$(admLogin)) = UCase$(loginAlvo) Then
            autor = loginAlvo & " (primeiro acesso)"
            Exit Function
        End If
        Autorizar = "Primeiro acesso: defina antes a senha de um ADMIN (login do administrador = o login dele)."
        Exit Function
    End If
    r = LinhaDoLogin(lo, autor)
    If r = 0 Then Autorizar = "Administrador ou senha inválidos.": Exit Function
    If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_CARGO).Value))) <> CARGO_ADMIN Then
        Autorizar = "Só um ADMIN pode cadastrar ou alterar usuários.": Exit Function
    End If
    If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(r, C_SIT).Value))) = "INATIVO" Then
        Autorizar = "Administrador inativo.": Exit Function
    End If
    h = CStr(lo.DataBodyRange.Cells(r, C_HASH).Value)
    If Not mSenha.VerificarSenha(admSenha, h) Then Autorizar = "Administrador ou senha inválidos."
End Function

Private Function ExisteAdminComSenha(ByVal lo As ListObject) As Boolean
    Dim i As Long
    If lo.ListRows.Count = 0 Then Exit Function
    For i = 1 To lo.ListRows.Count
        If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(i, C_CARGO).Value))) = CARGO_ADMIN And _
           UCase$(Trim$(CStr(lo.DataBodyRange.Cells(i, C_SIT).Value))) <> "INATIVO" And _
           mSenha.EhHashPbkdf2(CStr(lo.DataBodyRange.Cells(i, C_HASH).Value)) Then
            ExisteAdminComSenha = True
            Exit Function
        End If
    Next i
End Function

Private Function SenhaForte(ByVal s As String) As Boolean
    Dim i As Long, ch As String, letra As Boolean, digito As Boolean
    If Len(s) < SENHA_MIN Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[0-9]" Then digito = True
        If UCase$(ch) <> LCase$(ch) Then letra = True
    Next i
    SenhaForte = letra And digito
End Function

Private Function CargoValido(ByVal c As String) As String
    Dim x As Variant
    For Each x In Cargos()
        If UCase$(Trim$(c)) = UCase$(CStr(x)) Then CargoValido = CStr(x): Exit Function
    Next x
End Function

' ---------------------------------------------------------------- protecao (ADR-113)
' REGISTRO_DE_USUARIOS e LOG_CADASTRO ficam protegidas: sem o ADMIN, ninguem troca cargo, hash ou situacao a mao.
' A coluna ASSINATURA (E) fica desbloqueada; com o ADMIN logado (LIBERAR) a aba inteira fica livre ate BLOQUEAR.
Public Sub ProtegerCadastro()
    Dim nm As Variant
    On Error Resume Next
    For Each nm In Array(ABA, ABA_LOG)
        ThisWorkbook.Worksheets(nm).Protect Password:=SENHA_ABAS, DrawingObjects:=True, Contents:=True, _
            Scenarios:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True
    Next nm
End Sub

' ThisWorkbook do central (instalado pelo instalar_cadastro_central.py): o arquivo vai para o disco sempre protegido,
' tambem no Ctrl+B e no "Salvar" ao fechar com o ADMIN logado; ao abrir, protege de novo.
Public Sub AntesDeSalvar()
    ProtegerCadastro
End Sub

Public Sub DepoisDeSalvar()
    Reproteger
End Sub

' protege, exceto a aba do cadastro enquanto um ADMIN estiver logado
Private Sub Reproteger()
    ProtegerCadastro
    If Len(mAdmLiberado) > 0 Then Destravar
End Sub

Private Sub Destravar()
    On Error Resume Next
    ThisWorkbook.Worksheets(ABA).Unprotect SENHA_ABAS
End Sub

Private Function TabelaUsuarios() As ListObject
    Set TabelaUsuarios = ThisWorkbook.Worksheets(ABA).ListObjects(TABELA)
End Function

' Linha (1..n) do login na tabela, sem diferenciar maiusculas; 0 = nao ha.
Private Function LinhaDoLogin(ByVal lo As ListObject, ByVal login As String) As Long
    Dim i As Long
    If lo.ListRows.Count = 0 Or Len(Trim$(login)) = 0 Then Exit Function
    For i = 1 To lo.ListRows.Count
        If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(i, C_LOGIN).Value))) = UCase$(Trim$(login)) Then
            LinhaDoLogin = i
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------- trilha
Private Sub RegistrarLog(ByVal autor As String, ByVal acao As String, ByVal alvo As String, ByVal detalhe As String)
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_LOG)
    If ws Is Nothing Then Exit Sub
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < 3 Then r = 3
    ws.Unprotect SENHA_ABAS
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 1).NumberFormat = "dd/mm/yyyy hh:mm:ss"
    ws.Cells(r, 2).Value = Environ$("USERNAME")
    ws.Cells(r, 3).Value = autor
    ws.Cells(r, 4).Value = acao
    ws.Cells(r, 5).Value = alvo
    ws.Cells(r, 6).Value = detalhe
    ws.Protect Password:=SENHA_ABAS, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
        AllowFormattingColumns:=True, AllowFormattingRows:=True
End Sub
