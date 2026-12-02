# -*- coding: utf-8 -*-
"""instalar_adr104.py -- ADR-104 (entrega 50, 02/12/2026): decisoes do usuario sobre o plano de CQ e as especificacoes.

Uso:  python instalar_adr104.py <Bioquimica|Hematologia> <arquivo.xlsm> [--sem-salvar]

1. VBA atual (mPlanoQC: 4,00 usa a faixa 3-4 e 5,00 a faixa 4-5, como a classificacao do ADR-103) e a mesma conta em
   Cfg_PlanoQC!B2 (regras iluminadas do Painel).
2. "Inadequado"/"Ruim"/"Inaceitavel" -> "Insatisfatório" no retorno do Sigma (Bio Painel A57; tblPlanoQC_Sigma).
3. ESPQ FONTE ganha "Sem especificação do CLIA ou VB" (escolha do profissional, nunca automatica): ETp e Sigma "-"
   (formulas que ja existem), Estatistica X = todas as regras do motor, todas iluminadas no Painel e o aviso em A57/A58.
   N, run size e frequencia continuam "-": a frequencia e definida pela equipe, fora do sistema.
Idempotente; qualquer falha para ANTES de salvar. Roda no fim da cadeia (depois do 068/069/075).
"""
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))

MUDANCAS = []
SEM = 'Sem especificação do CLIA ou VB'
L0, L1 = 4, 43
B2 = ('=IF(NOT(ISNUMBER($B$1)),0,SUMPRODUCT('
      '((($A$4:$A$9<$B$1)+($A$4:$A$9=$B$1)*($A$4:$A$9<>4)*($A$4:$A$9<>5))>0)*'
      '((($B$4:$B$9>$B$1)+($B$4:$B$9=$B$1)*(($B$4:$B$9=4)+($B$4:$B$9=5)))>0)*ROW($A$4:$A$9))-3)')
B2_VELHA = '=IF(NOT(ISNUMBER($B$1)),0,SUMPRODUCT(($A$4:$A$9<=$B$1)*($B$4:$B$9>$B$1)*ROW($A$4:$A$9))-3)'
F1 = f'=IFERROR(IF(INDEX(espFonte,MATCH(selAnalito,Especificações!$A${L0}:$A${L1},0))=$F$2,1,0),0)'
AVISO = 'SEM ESPECIFICAÇÃO DO CLIA OU VB — todas as regras de Westgard disponíveis; regras e frequência do CQ definidas pelo serviço.'


def log(m):
    print(m, flush=True)


def por(cel, f, velhas):
    """Escreve f em cel se ela tiver uma das formulas conhecidas; diferente de todas = para."""
    def n(s):
        return s.replace(' ', '')
    atual = str(cel.Formula)
    if n(atual) == n(f):
        return
    if n(atual) not in [n(v) for v in velhas]:
        raise SystemExit(f'{cel.Parent.Name}!{cel.Address} inesperada: {atual[:200]!r} -- nada foi salvo')
    cel.Formula = f
    MUDANCAS.append(f'{cel.Parent.Name}!{cel.Address}')


def plano(wb):
    c = wb.Worksheets('Cfg_PlanoQC')
    if [c.Range(f'A{r}').Value for r in (8, 9)] != [2.0, -999.0]:
        raise SystemExit('Cfg_PlanoQC A8:A9 inesperadas -- nada foi salvo')
    por(c.Range('B2'), B2, [B2_VELHA])
    por(c.Range('E1'), 'Analito do Painel sem especificação (1 = sim)', [''])
    por(c.Range('E2'), 'Texto da opção em ESPQ FONTE', [''])
    por(c.Range('F2'), SEM, [''])
    wb.Names.Add(Name='fonteSemEspec', RefersTo='=Cfg_PlanoQC!$F$2')
    wb.Names.Add(Name='painelSemEspec', RefersTo='=Cfg_PlanoQC!$F$1')
    por(c.Range('F1'), F1, [''])
    for col in 'JKLMN':
        velha = f'=IF(OR(NOT(ISNUMBER($B$1)),$B$2<1),0,INDEX({col}$4:{col}$9,$B$2))'
        por(c.Range(f'{col}11'), f'=IF($F$1=1,1,{velha[1:]})', [velha])
    por(c.Range('C8'), 'Insatisfatório', ['Ruim'])
    por(c.Range('C9'), 'Insatisfatório', ['Inaceitável'])


def painel(wb, bio):
    p = wb.Worksheets('Painel')
    if bio:
        resto = ('IF(sigmaDoPlano<3,"DESEMPENHO {} — CQ intensivo pode não ser suficiente. Investigar Bias, CV e '
                 'desempenho do método.","Plano de CQ aplicável para o Sigma deste analito.")')
        por(p.Range('A57'),
            f'=IF(painelSemEspec=1,"{AVISO}",IF(NOT(ISNUMBER(sigmaDoPlano)),"",{resto.format("INSATISFATÓRIO")}))',
            [f'=IF(NOT(ISNUMBER(sigmaDoPlano)),"",{resto.format("INADEQUADO")})'])
        return
    if p.Range('A58').MergeArea.Count == 1:
        if any(str(x.Formula) for x in p.Range('A58:O58').Cells):
            raise SystemExit('Painel A58:O58 ocupada -- nada foi salvo')
        p.Range('A58:O58').Merge()
        p.Range('A58').Font.Size = 8
        p.Range('A58').Font.Bold = True
        MUDANCAS.append('Painel A58:O58 mesclada (aviso)')
    por(p.Range('A58'), f'=IF(painelSemEspec=1,"{AVISO}","")', [''])


def especificacoes(wb):
    import instalar_integracao as ii
    s = wb.Worksheets(ii.aba_espec(wb))
    r = s.Range(f'S{L0}:S{L1}')
    if str(s.Range(f'S{L0}').Validation.Formula1).replace(',', ';') != ';'.join(('CLIA', 'VB', 'FAB', SEM)):
        sep = wb.Application.International[5 - 1]          # xlListSeparator (como no instalar_adr075)
        r.Validation.Delete()
        r.Validation.Add(3, 1, 1, sep.join(('CLIA', 'VB', 'FAB', SEM)))
        r.Validation.InputTitle = 'Especificação do ETp'
        r.Validation.InputMessage = ('CLIA (coluna K), VB (R: CVi e CVg) ou FAB (M). Sem nenhuma delas: "Sem '
                                     'especificação do CLIA ou VB" (todas as regras de Westgard).')
        MUDANCAS.append('ESPQ FONTE: opção nova na lista')
    for aba in (s, wb.Worksheets('Analitos')):
        if aba.Columns(19).ColumnWidth < 27:
            aba.Columns(19).ColumnWidth = 27.5             # o texto da opcao cabe inteiro
            MUDANCAS.append(f'{aba.Name} coluna S mais larga')


def estatistica(wb):
    from instalar_adr064 import LIN_TAB as L, ultima_linha_tabela
    e = wb.Worksheets('Estatística')
    ult = ultima_linha_tabela(e)
    miolo = f'IF(NOT(ISNUMBER($L{L})),"",mPlanoQC.PlanoQC($L{L},"REGRAS"))'
    nova = f'=IF($K{L}="-",IF($I{L}=fonteSemEspec,mPlanoQC.RegrasImplementadas(),"-"),{miolo})'
    f = str(e.Range(f'X{L}').Formula)
    if f != nova:
        if f != f'=IF($K{L}="-","-",{miolo})':
            raise SystemExit(f'Estatística!X{L} inesperada: {f[:200]!r} -- nada foi salvo')
        e.Range(f'X{L}:X{ult}').Formula = nova
        MUDANCAS.append(f'Estatística X{L}:X{ult}')
    if e.Range(f'I{L}').ShrinkToFit is not True:
        e.Range(f'I{L}:I{ult}').ShrinkToFit = True
        MUDANCAS.append('Estatística I reduzir para caber')


def fumaca(ex, wb):
    ex.xl.CalculateFull()
    ex.esperar()
    a = {s: str(ex.run(f"'{wb.Name}'!mPlanoQC.PlanoQC", s, 'REGRAS')) for s in (6.0, 5.5, 5.0, 4.5, 4.0, 3.5, 3.0)}
    if not (a[5.0] == a[4.5] != a[5.5] and a[4.0] == a[3.5] != a[4.5] and a[3.0] == a[3.5] and a[6.0] != a[5.5]):
        raise SystemExit(f'fumaca: plano nas fronteiras {a} -- nada foi salvo')
    for aba, end in (('Cfg_PlanoQC', 'A1:N12'), ('Painel', 'A44:U60'), ('Estatística', 'X14:X133')):
        ruins = [c.Address for c in wb.Worksheets(aba).Range(end).Cells
                 if str(c.Text).startswith('#') and str(c.Text).strip('#')]
        if ruins:
            raise SystemExit(f'fumaca: erro de formula em {aba} {ruins[:5]} -- nada foi salvo')
    log(f'   ok: fronteiras do plano {a}')


def main(produto, caminho, salvar=True):
    import xlh
    import instalar_integracao as ii
    import codigo_atual
    from instalar_seguranca_usuarios import foto_protecao, devolver_protecao
    try:
        sys.stdout.reconfigure(errors='replace')
    except Exception:                                   # noqa: BLE001
        pass
    caminho = os.path.abspath(caminho)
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
        ex.xl.Calculation = -4135
        log('2. plano, Painel, Especificações e Estatística')
        plano(wb)
        painel(wb, produto.startswith('Bio'))
        especificacoes(wb)
        estatistica(wb)
        ex.xl.Calculation = -4105
        log('3. fumaca')
        fumaca(ex, wb)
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
