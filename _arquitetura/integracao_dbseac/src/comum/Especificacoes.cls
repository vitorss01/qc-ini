Option Explicit
' Aba do MOTOR -- "Especificações" depois do ADR-074 (antes: "Analitos"). Catalogo de analitos, escolha da
' fonte (CLIA/VB/FAB), biblioteca anual de especificacoes e o LOTE EM ANALISE.
' E4:J43 (Media/DP do lote em analise) -> gravados NA HORA na LotesStore, com trilha (ADR-049)
' e com o retrato da especificacao vigente (ADR-073).
' loteEdicao (seletor ao lado do titulo) -> escolher aqui = escolher no Painel (H3) (ADR-073).
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim sel As Range
    On Error Resume Next
    Set sel = ThisWorkbook.Names("loteEdicao").RefersToRange
    On Error GoTo 0
    If Not sel Is Nothing Then
        If Not Intersect(Target, sel) Is Nothing Then
            mLotes.LoteEdicaoMudou
            Exit Sub
        End If
    End If
    If Not Intersect(Target, Me.Range("A4:A43")) Is Nothing Then
        ' ADR-108: analito novo ou renomeado no catalogo -> entra sozinho no mapa do CEQ (EQA_Base W:Y)
        mEQA.SincronizarMapaAnalitos
    End If
    If Intersect(Target, Me.Range("E4:J43")) Is Nothing Then
        mEstatistica.EspecificacaoMudou       ' T50-2: fonte (S) ou biblioteca anual -> ETp do topo do Painel
        Exit Sub
    End If
    mLotes.ParametroEditado Target
End Sub
