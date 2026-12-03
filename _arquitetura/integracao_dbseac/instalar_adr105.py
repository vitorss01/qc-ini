# -*- coding: utf-8 -*-
"""instalar_adr105.py -- ADR-105 (entrega 51, 02/12/2026): filtro unico, visto e editado no Painel e na Estatistica.

Uso:  python instalar_adr105.py <Bioquimica|Hematologia> <arquivo.xlsm> [--sem-salvar]

1. VBA atual (mEstatistica da Hema por dia, mLotes.FiltroPelaEstatistica, mApp.AnoEscolhido, modulos das abas).
2. Estatistica: Ano, Periodo, Lote, De e Ate = espelhos do Painel (formulas do proprio modulo da aba: ReporEspelhos),
   desbloqueados e com as listas do Painel. Hema: AF3/AF4 pela data do Painel; F4 = linha de situacao escrita pelo VBA.
3. Alerta ambar no Ate (Painel G4 e Estatistica) quando ele esconde os ultimos resultados do lote em analise.
Idempotente; qualquer falha para ANTES de salvar. Roda no fim da cadeia (depois do 104, antes da blindagem).
"""
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))

MUDANCAS = []
AMBAR = (0x99E6FF, 0x00579C)                                # fundo e fonte (BGR) do "Marginal" do ADR-101
ROTULO_LOTE = '=IF(loteSel="","(Painel em TODOS; aqui: só o lote em uso)","(o mesmo do Painel)")'
DICA = 'É o mesmo filtro do Painel. Mudar aqui muda o gráfico de lá.'
CAMPOS = {True: {'ano': 'D4', 'periodo': 'F4', 'lote': 'H4', 'de': 'B5', 'ate': 'D5'},
          False: {'ano': 'B3', 'periodo': 'D3', 'lote': 'B4', 'de': 'B5', 'ate': 'D5'}}


def log(m):
    print(m, flush=True)


def por(cel, v, velhos):
    """Escreve v (texto/formula) se a celula tiver um dos conteudos conhecidos ('*' = comeca com); senao para."""
    a = str(cel.Formula)
    if a == v:
        return
    if not any(a == x or (x.endswith('*') and a.startswith(x[:-1])) for x in velhos):
        raise SystemExit(f'{cel.Parent.Name}!{cel.Address} inesperada: {a[:160]!r} -- nada foi salvo')
    cel.Formula = v
    MUDANCAS.append(f'{cel.Parent.Name}!{cel.Address}')


def formatar(dest, orig):
    """Formato da celula orig em dest (sem mudar valor)."""
    orig.Copy()
    dest.PasteSpecial(-4122)
    dest.Application.CutCopyMode = False


def hema(wb, e):
    import camada_dados as cd
    if str(e.Range('A3').Value) == 'Ano De':
        log(f'   Ano De/Ate antigos (descartados; vale o Painel): {e.Range("B3").Value!r} / {e.Range("D3").Value!r}')
        for c in ('B3', 'D3'):
            e.Range(c).Validation.Delete()
            e.Range(c).ClearContents()
        formatar(e.Range('A5'), e.Range('A4'))
        formatar(e.Range('C5'), e.Range('C3'))
        formatar(e.Range('B5'), e.Range('B3'))
        formatar(e.Range('D5'), e.Range('D3'))
        e.Range('A5').ClearContents()                        # aviso do ADR-097 (agora em F4)
    por(e.Range('A3'), 'Ano', ['Ano De'])
    por(e.Range('C3'), 'Período', ['Ano Até'])
    por(e.Range('A5'), 'De', [''])
    por(e.Range('C5'), 'até', [''])
    por(e.Range('C4'), ROTULO_LOTE, ['(refletido do Painel)'])
    por(e.Range('AE3'), 'Início efetivo (Painel De)', ['Início efetivo (Ano De)'])
    por(e.Range('AE4'), 'Fim efetivo (Painel Até)', ['Fim efetivo (Ano Até)'])
    por(e.Range('AF3'), '=N(Painel!$G$3)', ['=IF(N($B$3)=0,0,DATE($B$3,1,1))'])
    por(e.Range('AF4'), '=N(Painel!$G$4)', ['=IF(N($B$3)=0,0,DATE(MAX($B$3,$D$3),12,31))'])
    for c in ('B5', 'D5'):
        cd.fmt_data(e.Range(c), 'dd/mm/yyyy;;')
    e.Range('F4').ShrinkToFit = False
    e.Range('F4').WrapText = False


def bio(wb, e):
    por(e.Range('E4'), 'Período', ['(refletido do Painel)'])
    por(e.Range('E5'), '(as mesmas datas do Painel)', ['(replicado do Painel automaticamente)', '(só vale com*'])
    por(e.Range('I4'), ROTULO_LOTE, ['(refletido do Painel)'])


def tecnicas(wb, e, b):
    """Celulas tecnicas bloqueadas: lote em analise (Estat_Lote) e o ultimo resultado dele. Bio: C:F sem ler o espelho H4."""
    ult = ('_xlfn.MAXIFS(tblCQ_Final[DATA],tblCQ_Final[PARTICIPA_ESTATISTICA],"SIM",tblCQ_Final[LOTE],$AF$5'
           + (',tblCQ_Final[EQUIPAMENTO],Painel!$L$4' if b else '') + ')')
    por(e.Range('AE5'), 'Lote em análise (técnico)', [''])
    por(e.Range('AF5'), '=loteAnalise', [''])
    por(e.Range('AE6'), 'Último resultado do lote', [''])
    if not str(e.Range('AF6').Formula).startswith('=IFERROR(INT('):
        por(e.Range('AF6'), f'=IFERROR(INT({ult}),0)', [''])
    t = e.Range('AE5:AF6')
    t.Font.Size = 8
    t.Font.Color = 0x808080
    t.Locked = True
    import camada_dados as cd
    cd.fmt_data(e.Range('AF6'), 'dd/mm/yyyy;;')              # ADR-095: 'yyyy' por NumberFormat vira texto no pt-BR
    n = wb.Names('Estat_Lote')
    if not str(n.RefersTo).endswith('$AF$5'):
        wb.Names.Add('Estat_Lote', f"='{e.Name}'!$AF$5")     # .RefersTo gravava o texto L5C32 (a mesma armadilha do ADR-064)
        MUDANCAS.append('Estat_Lote -> AF5')
    if wb.Names('Estat_Lote').RefersToRange.Address != '$AF$5':
        raise SystemExit('Estat_Lote nao aponta para AF5 -- nada foi salvo')
    if b and '$H$4' in str(e.Range('C14').Formula):
        r = e.Range('C14:F93')
        r.Formula = tuple(tuple(str(x).replace('$H$4', 'loteAnalise') for x in ln) for ln in r.Formula)
        if '$H$4' in str(e.Range('F93').Formula):
            raise SystemExit('C14:F93 ainda le $H$4 -- nada foi salvo')
        MUDANCAS.append('C14:F93: lote = loteAnalise')


def lista(cel, f1, titulo):
    """Lista suspensa igual a do Painel; a recusa do que nao esta na lista e do VBA (mensagem propria), como no Painel."""
    v = cel.Validation
    try:
        if str(v.Formula1) == f1 and str(v.InputMessage) == DICA:
            return
    except Exception:                                       # noqa: BLE001 (sem validacao)
        pass
    v.Delete()
    v.Add(3, 1, 1, f1)
    v.IgnoreBlank = True
    v.InputTitle = titulo
    v.InputMessage = DICA
    v.ShowError = False
    MUDANCAS.append(f'Estatística {cel.Address}: lista')


def campos(ex, wb, e, b):
    c, p = CAMPOS[b], wb.Worksheets('Painel')
    for k in c.values():
        if e.Range(k).MergeCells:
            raise SystemExit(f'Estatística!{k} mesclada -- nada foi salvo')
        e.Range(k).Locked = False
    antes = [str(e.Range(k).Formula) for k in c.values()]
    ex.run(f"'{wb.Name}'!{e.CodeName}.ReporEspelhos")       # a fonte das formulas e o modulo da aba
    ex.xl.EnableEvents = False
    for k, a in zip(c.values(), antes):
        if not str(e.Range(k).Formula).startswith('='):
            raise SystemExit(f'Estatística!{k} sem o espelho ({e.Range(k).Formula!r}) -- nada foi salvo')
        if a != str(e.Range(k).Formula):
            MUDANCAS.append(f'Estatística {k}: {e.Range(k).Formula}')
    lista(e.Range(c['ano']), '=lstAnosCIQ', 'Ano')
    lista(e.Range(c['lote']), '=lstLotes', 'Lote')
    lista(e.Range(c['periodo']), str(p.Range('K4').Validation.Formula1), 'Período')     # separador do Excel (ADR-095)
    for k in c.values():                                    # o rotulo do Painel K4 e mais largo que estas celulas
        e.Range(k).WrapText = False
        e.Range(k).ShrinkToFit = True
    if not b:
        e.Range(c['periodo']).Font.Size = 10


def alerta(wb, e, b):
    """Ate do Painel anterior ao ultimo resultado do lote em analise: o filtro esconde o que acabou de chegar."""
    from instalar_adr101 import local
    f = '=AND(Painel!$G$4<>"",N(Painel!$G$4)<N(Estatística!$AF$6))'
    for ws, c in ((wb.Worksheets('Painel'), 'G4'), (e, CAMPOS[b]['ate'])):
        fcs = ws.Range(c).FormatConditions
        if any('$AF$6' in str(getattr(fcs(i), 'Formula1', '')) for i in range(1, fcs.Count + 1)):
            continue
        fc = fcs.Add(2, None, local(ws, f))
        fc.Interior.Color, fc.Font.Color, fc.Font.Bold = AMBAR[0], AMBAR[1], True
        MUDANCAS.append(f'{ws.Name} {c}: alerta do Até antigo')


def fumaca(ex, wb, e, b):
    ex.xl.CalculateFull()
    ex.esperar()
    p = wb.Worksheets('Painel')
    c = CAMPOS[b]
    for k, nome in (('ano', 'K3'), ('periodo', 'K4')):
        if k == 'ano' and b:
            continue                                        # Bio D4 fica vazio em "Tudo" (ADR-095)
        if str(e.Range(c[k]).Value or '') != str(p.Range(nome).Value or ''):
            raise SystemExit(f'fumaca: Estatística {c[k]} != Painel {nome} -- nada foi salvo')
    ruins = [x.Address for x in e.Range('A3:M5').Cells if str(x.Text).startswith('#') and str(x.Text).strip('#')]
    if ruins:
        raise SystemExit(f'fumaca: erro de formula em Estatística {ruins} -- nada foi salvo')
    log(f'   ok: lote {e.Range(c["lote"]).Text!r} ano {e.Range(c["ano"]).Text!r} período {e.Range(c["periodo"]).Text!r} '
        f'{e.Range(c["de"]).Text!r} a {e.Range(c["ate"]).Text!r}')
    if not b:
        log(f'   F4: {e.Range("F4").Text!r}')


def main(produto, caminho, salvar=True):
    import xlh
    import instalar_integracao as ii
    import codigo_atual
    from instalar_seguranca_usuarios import foto_protecao, devolver_protecao
    try:
        sys.stdout.reconfigure(errors='replace')
    except Exception:                                       # noqa: BLE001
        pass
    caminho = os.path.abspath(caminho)
    b = produto.startswith('Bio')
    ex = xlh.Excel()
    log(f'EXCEL_PID {ex.pid}')
    try:
        wb = ex.abrir(caminho)
        if wb.ReadOnly:
            raise SystemExit(f'arquivo aberto SOMENTE LEITURA (outra instancia o segura): {caminho}')
        estrutura = bool(wb.ProtectStructure)
        foto = foto_protecao(wb)
        ii.desproteger_tudo(wb)
        ex.xl.EnableEvents = False
        log('1. VBA (todo o codigo atual das fontes: codigo_atual.py)')
        codigo_atual.instalar(ex, wb, produto, log)
        ex.xl.EnableEvents = False
        ex.xl.Calculation = -4135
        log('2. Estatística: filtro único')
        e = wb.Worksheets('Estatística')
        (bio if b else hema)(wb, e)
        tecnicas(wb, e, b)
        campos(ex, wb, e, b)
        alerta(wb, e, b)
        ex.xl.Calculation = -4105
        log('3. números da Estatística refeitos com o filtro do Painel')
        ex.run(f"'{wb.Name}'!mEstatistica.AtualizarEstatistica", teto=900)
        log('4. fumaca')
        fumaca(ex, wb, e, b)
        ex.xl.EnableEvents = False
        devolver_protecao(wb, foto)
        if estrutura:
            wb.Protect(ii.SENHA, True, False)
        log(f'MUDANCAS {len(MUDANCAS)}' + (': ' + '; '.join(MUDANCAS) if MUDANCAS else ''))
        if salvar:
            antes = os.path.getmtime(wb.FullName)
            wb.Save()
            if os.path.getmtime(wb.FullName) == antes:
                raise SystemExit('o Save nao chegou ao arquivo (data de gravacao igual) -- conferir')
            log('salvo')
    finally:
        ex.fechar()


if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) < 2:
        raise SystemExit(__doc__)
    main(a[0], a[1], salvar='--sem-salvar' not in a)
