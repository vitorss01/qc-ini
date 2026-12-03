' Painel (Bioquimica) -- ADR-049/050/054. O MESMO mapa de celulas da Hematologia:
'   B3 / C3 ... analito: B3 pelo spinner, C3 escolhendo o nome na lista
'   H3 ........ lote EM ANALISE (lista de lotes cadastrados)
'   G3 / G4 ... periodo De/Ate (as datas que o Calc realmente filtra)
'   K3 / K4 ... Ano / Periodo: atalho que PREENCHE G3/G4
'   M4 ........ provedor do controle externo deste analito (so a Bioquimica)
'   L4 ........ EQUIPAMENTO em analise (selEquipamento; so a Bioquimica) -- ADR-057
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error Resume Next
    ' ADR-078: o usuario mexeu no filtro -- o que ele escolheu vale (o filtro da rotina guardado e o aviso saem)
    If Not Intersect(Target, Me.Range("B3:C3,G3:G4,K3:K4,L4")) Is Nothing Then
        mLotes.EsquecerFiltroRotina
    End If
    If Not Intersect(Target, Me.Range("K3:K4")) Is Nothing Then
        If Intersect(Target, Me.Range("K4")) Is Nothing Then mApp.AnoEscolhido      ' ADR-105: so o Ano mudou
        mApp.AplicarFiltroAnoMes
        mEstatistica.FiltroMudou
    End If
    If Not Intersect(Target, Me.Range("H3")) Is Nothing Then
        ' ADR-049: lote em analise. Carrega media/DP/limites DESSE lote.
        mLotes.TrocarLoteAnalise
    End If
    If Not Intersect(Target, Me.Range("C3")) Is Nothing Then
        ' ADR-050: escolher o analito pelo NOME (lista), sem 30 cliques no spinner
        mApp.AnalitoEscolhido Me.Range("C3")
    End If
    If Not Intersect(Target, Me.Range("B3")) Is Nothing Then
        ' analito: refaz o motor so se ele ficou para tras (o spinner ja refaz)
        mEstatistica.PainelMudou
    End If
    If Not Intersect(Target, Me.Range("G3,G4")) Is Nothing Then
        ' ADR-090 (OC-0040): De/Ate digitados -> K4 "Personalizado" e K3 = o ano das datas
        mApp.PeriodoPersonalizado
        ' periodo: a janela de corridas do motor depende do fim do periodo
        mEstatistica.FiltroMudou
    End If
    If Not Intersect(Target, Me.Range("L4")) Is Nothing Then
        ' ADR-057: DIMENSION 1 / DIMENSION 2 -- cada equipamento e uma serie propria
        mEstatistica.EquipMudou
    End If
    If Not Intersect(Target, Me.Range("M4")) Is Nothing Then
        Application.EnableEvents = False
        mEstatistica.GravarProvedorAnalito Me.Range("C3").Value, CStr(Me.Range("M4").Value)
        Me.Range("M4").Formula = "=IFERROR(INDEX('" & mLotes.AbaEspec() & "'!$AR$4:$AR$43,MATCH($C$3,'" & _
                                 mLotes.AbaEspec() & "'!$A$4:$A$43,0)),""CAP"")"     ' ADR-074: aba do motor
        Application.EnableEvents = True
    End If
    ' ADR-102: secao do rodape (linhas 97-183). Lote/periodo -> apuracao dos alvos, grade e observacoes do lote;
    ' grade da referencia da bula/Unity (B115:H154) -> grava na RefBulaStore e verifica os resultados
    If Not Intersect(Target, Me.Range("B98:C98,E98,G98")) Is Nothing Then
        mAlvosRef.SecaoMudou
    End If
    If Not Intersect(Target, Me.Range("B115:H154")) Is Nothing Then
        mAlvosRef.GradeEditada Target
    End If
    ' ADR-102 (adendo): excecao temporaria -- Lote anterior digitado (E107:F108) puxa o DP desse lote da
    ' LotesStore; trocar o analito tranca de novo a digitacao manual liberada para outro lote|analito
    If Not Intersect(Target, Me.Range("E107:F108")) Is Nothing Then
        mAlvosRef.ManualEditado Target
    End If
    If Not Intersect(Target, Me.Range("B3:C3")) Is Nothing Then
        mAlvosRef.ManualContextoMudou
    End If
End Sub

Private Sub Worksheet_Activate()
    mUI.SpinnerLimites                    ' ADR-062
    mEstatistica.AquecerMotor             ' ADR-062: quente sai na hora
    mEstatistica.GarantirMotorDoPainel
    AtualizarEixos
    mUI.PainelEncaixar                    ' ADR-063: todos os graficos inteiros na tela
    mUI.AjustarGraficos
    HookCharts
    mUI.GrafVigiaLigar                    ' ADR-061: graficos acompanham o zoom sem clique
End Sub

' ADR-061: sair do Painel (navegacao; logout -- LockApp ativa o Login) para o vigia.
Private Sub Worksheet_Deactivate()
    On Error Resume Next
    mUI.GrafVigiaDesligar
End Sub

' ADR-054/061: o clique ainda reajusta na hora; o vigia (mUI) cobre o zoom sem clique.
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    On Error Resume Next
    mUI.AjustarGraficos
    mUI.GrafVigiaLigar                    ' ADR-061: religa se a corrente morreu (reset, fechamento cancelado)
End Sub
