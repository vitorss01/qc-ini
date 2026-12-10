' Liberacao -- ADR-113: liberacao do equipamento POR CORRIDA. Duplo clique na linha da corrida:
'   C:E (INICIADO -- tecnico, 1a analise) ou F:H (FINALIZADO -- analista, liberacao oficial) abre o login e a senha;
'   conferidos na tabela Profissionais Registrados, a linha recebe o nome completo, a data e hora e a assinatura (imagem).
' A regra (quem pode finalizar) e a gravacao ficam no mSeguranca.AssinarCom.

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    If Target.Row < 4 Then Exit Sub
    If Target.Column < LIB_INI Or Target.Column > LIB_FIM + 2 Then Exit Sub
    If Trim$(CStr(Me.Cells(Target.Row, 2).Value)) = "" Then Exit Sub
    Cancel = True
    If Target.Column < LIB_FIM Then
        Assinar Me.Cells(Target.Row, LIB_INI), "INICIADO"
    Else
        Assinar Me.Cells(Target.Row, LIB_FIM), "FINALIZADO"
    End If
End Sub
