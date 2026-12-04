' Aba Estatistica (Hematologia) -- ADR-105 (02/12/2026): o filtro e UM so, o do Painel, e pode ser mudado aqui ou la.
'   B3 Ano, D3 Periodo, B4 Lote, B5 De, D5 Ate sao ESPELHOS (formulas). Ao digitar, o valor vai para o filtro do Painel
'   (mLotes.FiltroPelaEstatistica) e a celula volta a ser formula. Nenhum calculo le estas celulas.
'   ADR-089 (OC-0032): R4 (eqProvedor, o provedor do CEQ de TODOS os analitos) trocado -> PROVEDOR_ALTERADO no
'   Audit_Log com o antes (guardado quando a celula e selecionada) e o depois.
'   ADR-107 (03/12/2026): o provedor do CEQ passou a ser POR ANALITO, escolhido no Painel M4 (coluna AR da aba de
'   especificacoes), como na Bioquimica. O R4 (eqProvedor) continua para o resumo das rodadas (K5) e o BI.
Option Explicit

Private mProvAntes As String
Private Const FILTROS As String = "B3,D3,B4,B5,D5"

Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Me.Range("R4")) Is Nothing Then
        On Error Resume Next
        mCEQForm.ProvedorEQAlterado mProvAntes, CStr(Me.Range("R4").Value), "Estatística R4 (resumo das rodadas e BI; o viés de cada analito vem do Painel M4)"
        mProvAntes = CStr(Me.Range("R4").Value)
        On Error GoTo 0
    End If
    Dim alvo As Range, campo As String, v As Variant, r As String
    Set alvo = Intersect(Target, Me.Range(FILTROS))
    If alvo Is Nothing Then Exit Sub
    If mApp.Ocupado() Then Exit Sub
    If alvo.Cells.CountLarge > 1 Then
        ReporEspelhos
        If Application.Interactive Then MsgBox "Altere um filtro de cada vez. O filtro não foi alterado.", vbExclamation, "Estatística"
        Exit Sub
    End If
    v = alvo.Value
    campo = CampoDe(alvo.Address(False, False))
    ReporEspelhos                              ' a celula volta a ser espelho ANTES de mexer no filtro
    r = mLotes.FiltroPelaEstatistica(campo, v)
    If r <> "OK" And Application.Interactive Then MsgBox r, vbExclamation, "Estatística"
End Sub

Private Sub Worksheet_Activate()
    If Not mApp.Ocupado() Then ReporEspelhos   ' espelho sobrescrito com eventos desligados: volta, sem aplicar o valor
End Sub

Private Function CampoDe(ByVal cel As String) As String
    Select Case cel
    Case "B3": CampoDe = "ANO"
    Case "D3": CampoDe = "PERIODO"
    Case "B4": CampoDe = "LOTE"
    Case "B5": CampoDe = "DE"
    Case "D5": CampoDe = "ATE"
    End Select
End Function

' Devolve a formula de cada espelho (fonte unica: o instalar_adr105 tambem chama esta rotina). So escreve o que difere.
Public Sub ReporEspelhos()
    Dim ev As Boolean
    ev = Application.EnableEvents
    On Error GoTo fim
    Application.EnableEvents = False
    Espelho "B3", "=IF(Painel!$K$3="""","""",Painel!$K$3)"
    Espelho "D3", "=IF(Painel!$K$4="""","""",Painel!$K$4)"
    Espelho "B4", "=loteAnalise"
    Espelho "B5", "=IF(Painel!$G$3="""","""",Painel!$G$3)"
    Espelho "D5", "=IF(Painel!$G$4="""","""",Painel!$G$4)"
fim:
    Application.EnableEvents = ev
End Sub

' Uma colagem leva o formato de texto, a trava e a falta da lista da origem: tudo volta ao que era antes da formula
' (celula de texto guardaria "=..." como texto e o espelho nunca mais se repararia).
Private Sub Espelho(ByVal cel As String, ByVal f As String)
    Dim c As Range, prot As Boolean, lst As String
    Set c = Me.Range(cel)
    If c.HasFormula And CStr(c.Formula) = f And Not c.Locked Then Exit Sub
    prot = LiberarEscritaRapida(Me)
    On Error GoTo fim
    c.NumberFormat = IIf(cel = "B5" Or cel = "D5", "dd/mm/yyyy;;", "General")
    c.Locked = False
    c.Formula = f
    Select Case cel
    Case "B3": lst = "=lstAnosCIQ"
    Case "B4": lst = "=lstLotes"
    Case "D3": lst = Replace(CStr(ThisWorkbook.Names("filtroPeriodo").RefersToRange.Validation.Formula1), ";", ",")
    End Select
    If Len(lst) > 0 Then
        If Not TemLista(c) Then
            c.Validation.Delete
            c.Validation.Add 3, 1, 1, lst
            c.Validation.ShowError = False
        End If
    End If
fim:
    RestaurarProtecao Me, prot
End Sub

Private Function TemLista(ByVal c As Range) As Boolean
    On Error Resume Next
    TemLista = (c.Validation.Type = 3)
End Function

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error Resume Next
    If Not Intersect(Target, Me.Range("R4")) Is Nothing Then mProvAntes = CStr(Me.Range("R4").Value)
End Sub
