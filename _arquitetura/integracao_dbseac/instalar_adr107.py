# -*- coding: utf-8 -*-
"""instalar_adr107.py -- ADR-107 (03/12/2026): CEQ digitado direto nas abas, com data, sem teto de linhas e, na
Hematologia, provedor por analito pelo Painel.

Uso:  python instalar_adr107.py <Bioquimica|Hematologia> <arquivo.xlsm> [--sem-salvar]

Idempotente (a 2a execucao registra 0 mudancas). Passos:
  1. VBA de todas as fontes (codigo_atual.py: mEQA/mCEQ sem teto, mCEQForm com a digitacao direta e a Data, EQADados.cls,
     Painel.cls e Estatistica.cls da Hema) e a janela frmCEQ com o campo Data (ceq_form_spec.py); EXIGE compilacao;
  2. abas EQA.CAP_Dados e EQA.Controllab_Dados:
     - coluna "Data do resultado" no fim da tabela (dd/mm/aaaa, validacao de data, realce ambar da linha sem data);
     - colunas de digitacao (A..N, Q, R e a Data) destravadas no corpo; as de formula, travadas;
     - a ultima linha da tabela fica vazia (o usuario sempre tem onde digitar);
     - Z3 sem as faixas fixas de 5.000 linhas; Z5 conta os resultados sem data;
  3. Hematologia: coluna AR da aba de especificacoes ("Provedor EQA") preenchida com o provedor que estava no
     Estatística!R4 (nenhum valor muda); a Estatística le o provedor da linha (como a Bio); Painel M3/M4 com a escolha;
     o R4 (eqProvedor) continua para o resumo das rodadas (K5) e o BI, como o da Bio;
  4. fumaca: frmCEQ igual a especificacao; a Estatística igual a de antes (Hema, celula a celula); travas certas;
     ultima linha vazia; UltimaLinhaBase e ConsolidacaoPendente respondem; nenhuma formula do vies por analito
     (Estatística linha 14 em diante, Painel) usa eqProvedor (Hema).
  5. devolve a protecao como estava e salva com os eventos desligados. Qualquer falha para ANTES de salvar.
"""
import os
import re
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))
import instalar_integracao as ii  # noqa: E402,F401  (antes do xlh)
import xlh  # noqa: E402
import codigo_atual  # noqa: E402
import instalar_frm_inativar  # noqa: E402
import ceq_form_spec  # noqa: E402
from camada_dados import fmt_data  # noqa: E402
from instalar_seguranca_usuarios import foto_protecao, devolver_protecao  # noqa: E402

MUDANCAS = []
ABAS_CEQ = {'EQA.CAP_Dados': ('CAP', 'tblEQA_CAP_Dados'), 'EQA.Controllab_Dados': ('Controllab', 'tblEQA_Controllab_Dados')}
CAB_DATA = 'Data do resultado'
N_COLS_ANTES = 24                                  # A..X: digitacao A..R (O, P formulas) + apoio S..X
COLS_DIGITACAO = list(range(1, 15)) + [17, 18]     # A..N, Q, R (mCEQForm.ColunaDigitavelCEQ) + a Data
VAL_DATA_MSG = 'Digite a data do resultado do CEQ (dd/mm/aaaa), de 1990 até hoje (data futura não é aceita).'
# Realce da linha com analito e sem data. SEM referencia relativa: a parte relativa de uma regra criada por automacao e
# ancorada na selecao da aba (nao na 1a celula do intervalo), e a regra saia deslocada uma linha (revisao de 04/12, provado
# pelo DisplayFormat na fumaca). INDEX(coluna;ROW()) olha a propria linha em qualquer celula e nao e volatil.
CF_SEM_DATA = '=AND(INDEX($D:$D,ROW())<>"",INDEX(${c}:${c},ROW())="")'   # em ingles; vai para a lingua local por local_formula
AMBAR_FUNDO = 0x9CEBFF                             # BGR de RGB(255, 235, 156)
Z5_ROT = 'resultado(s) sem data'

# ADR-107: o Z3 das abas (ADR-089/090) deixa as faixas fixas de 5.000 linhas. instalar_adr089/090 conferem o Z3 na forma
# antiga: desfazer_faixas() devolve a forma deles (a cadeia reinstala o 089 e o 090 antes deste).
def _faixas(tab):
    return [('$D$2:$D$5000', f'INDEX({tab},0,4)'), ('$O$2:$O$5000', f'INDEX({tab},0,15)'),
            ('$P$2:$P$5000', f'INDEX({tab},0,16)'), ('EQA_Base!$A$2:$A$5001', 'EQA_Base!$A:$A')]


def _fim_variavel(velho):
    """'$D$2:$D$5000' -> regex que aceita qualquer ultima linha: o Excel ajusta a faixa quando uma linha e inserida
    dentro dela (a producao 51 tem $D$2:$D$5001 no Z3 do Controllab)."""
    return re.escape(re.sub(r'\d+$', '', velho)) + r'\d+(?!\d)'


def desfazer_faixas(f, aba):
    """Z3 do ADR-107 (ou com a faixa ajustada pelo Excel) -> a forma do 089/090 (para as conferencias deles)."""
    s = str(f or '')
    if aba in ABAS_CEQ:
        for velho, novo in _faixas(ABAS_CEQ[aba][1]):
            s = s.replace(novo, velho)
            s = re.sub(_fim_variavel(velho), lambda m, v=velho: v, s)
    return s


def aplicar_faixas(f, aba):
    s = str(f or '')
    for velho, novo in _faixas(ABAS_CEQ[aba][1]):
        s = re.sub(_fim_variavel(velho), lambda m, n=novo: n, s)
    return s


def log(m):
    print(m, flush=True)


def norm(f):
    return str(f or '').replace('_xlfn.', '').replace(' ', '').upper()


def col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


# ------------------------------------------------------------------ abas do CEQ
def tabela(wb, aba, nome):
    ws = wb.Worksheets(aba)
    try:
        lo = ws.ListObjects(nome)
    except Exception:                                  # noqa: BLE001
        raise SystemExit(f'{aba}: tabela {nome} nao encontrada -- nada foi salvo')
    if lo.Range.Column != 1 or lo.Range.Row != 1:
        raise SystemExit(f'{aba}: {nome} fora de A1 ({lo.Range.Address}) -- nada foi salvo')
    return ws, lo


def col_data(lo):
    for i in range(1, lo.ListColumns.Count + 1):
        if str(lo.ListColumns(i).Name) == CAB_DATA:
            return i
    return 0


def linha_com_dado(lo, r, cd):
    ws = lo.Parent
    for j in COLS_DIGITACAO + ([cd] if cd else []):
        v = ws.Cells(r, j).Value
        if v is not None and str(v).strip() != '':
            return True
    return False


def local_formula(ws, f_en):
    """Formula em ingles -> texto na lingua e no separador do Excel (FormatConditions e Validation leem assim), por uma
    celula de rascunho (AZ1) que volta vazia."""
    c = ws.Range('AZ1')
    if str(c.Formula or '') != '':
        raise SystemExit(f'{ws.Name}!AZ1 ocupada (rascunho da formula local) -- nada foi salvo')
    c.Formula = f_en
    loc = str(c.FormulaLocal)
    c.ClearContents()
    return loc


def nome_local_hoje(ws):
    """TODAY() no idioma do Excel (pt-BR: HOJE())."""
    return local_formula(ws, '=TODAY()').lstrip('=')


def fmt_local(wb, fmt):
    return fmt.replace('y', str(wb.Application.International[19 - 1] or 'y'))     # como camada_dados.fmt_data


def acrescentar_linha(lo, cd):
    """Como o mCEQForm.AcrescentarLinhaCEQ: formulas da linha de cima, data dd/mm/aaaa, travas."""
    lr = lo.ListRows.Add()
    for j in range(1, lo.ListColumns.Count + 1):
        c = lr.Range.Cells(1, j)
        if j in COLS_DIGITACAO or j == cd:
            c.Locked = False
        else:
            if lr.Index > 1 and not c.HasFormula:
                acima = lo.Parent.Cells(c.Row - 1, c.Column)
                if acima.HasFormula:
                    c.FormulaR1C1 = acima.FormulaR1C1
            c.Locked = True
    if cd:
        fmt_data(lr.Range.Cells(1, cd), 'dd/mm/yyyy')
    return lr.Range.Row


# ADR-107 (T52-1, Tester 04/12): o ListRows.Add estende as faixas acumuladas das colunas calculadas (R2C2:RC2 vira
# R2C2:R[1]C2) e a rodada nova sumia do Resumo do CEQ. O mesmo padrao do mCEQForm.RepararFormulasCEQ.
FAIXA_DESLOCADA = re.compile(r'(^|[^0-9\]])R2C([0-9]+):R\[-?[0-9]+\]C\2(?![0-9])')


def formula_canonica(f):
    return FAIXA_DESLOCADA.sub(r'\1R2C\2:RC\2', f)


def formulas_coluna(rg):
    v = rg.FormulaR1C1
    return [str(v)] if isinstance(v, str) else [str(x[0]) for x in v]


def reparar_formulas(lo, cd):
    """Volta as faixas deslocadas das colunas calculadas. Devolve quantas celulas mudaram."""
    n = 0
    if lo.DataBodyRange is None:
        return 0
    for j in range(1, lo.ListColumns.Count + 1):
        if j in COLS_DIGITACAO or j == cd:
            continue
        rg = lo.ListColumns(j).DataBodyRange
        for i, f in enumerate(formulas_coluna(rg), start=1):
            if f.startswith('='):
                g = formula_canonica(f)
                if g != f:
                    rg.Cells(i, 1).FormulaR1C1 = g
                    n += 1
    return n


def formulas_distintas(lo, cd):
    """{coluna: formulas R1C1 distintas} das colunas calculadas com mais de uma (cada coluna deve ter uma so)."""
    ruins = {}
    for j in range(1, lo.ListColumns.Count + 1):
        if j in COLS_DIGITACAO or j == cd:
            continue
        fs = {f for f in formulas_coluna(lo.ListColumns(j).DataBodyRange) if f.startswith('=')}
        if len(fs) > 1:
            ruins[j] = sorted(fs)
    return ruins


def abas_ceq(wb):
    sep = wb.Application.International[5 - 1]         # xlListSeparator (a CF e lida na lingua da interface)
    for aba, (prov, nome) in ABAS_CEQ.items():
        ws, lo = tabela(wb, aba, nome)
        if str(ws.Range('Z1').Value or '') != 'ESTADO DA CONSOLIDAÇÃO':
            raise SystemExit(f'{aba}!Z1 inesperada: {ws.Range("Z1").Value!r} -- nada foi salvo')
        cd = col_data(lo)
        if not cd:
            if lo.ListColumns.Count != N_COLS_ANTES:
                raise SystemExit(f'{aba}: {nome} com {lo.ListColumns.Count} colunas (esperado {N_COLS_ANTES}) -- nada foi salvo')
            cy = N_COLS_ANTES + 1
            fim = lo.Range.Row + lo.Range.Rows.Count - 1
            usado = wb.Application.WorksheetFunction.CountA(ws.Range(ws.Cells(1, cy), ws.Cells(max(fim, 2), cy)))
            if usado:
                raise SystemExit(f'{aba}: coluna {col(cy)} ocupada ao lado da tabela -- nada foi salvo')
            # NAO usar ListColumns.Add: ele desloca para a direita as celulas das linhas da tabela, e o painel Z1:Z4 iria
            # para AA (visto em 04/12 na copia da Hema). Cabecalho em Y1 + Resize nao desloca nada.
            ws.Cells(lo.Range.Row, cy).Value = CAB_DATA
            lo.Resize(ws.Range(lo.Range.Cells(1, 1), ws.Cells(fim, cy)))
            cd = col_data(lo)
            if cd != cy or lo.ListColumns.Count != N_COLS_ANTES + 1:
                raise SystemExit(f'{aba}: coluna Data nao entrou na tabela (col {cd}, {lo.ListColumns.Count} colunas) -- nada foi salvo')
            ws.Columns(cd).ColumnWidth = 12
            MUDANCAS.append(f'{aba}: coluna {col(cd)} "{CAB_DATA}"')
        if cd != N_COLS_ANTES + 1:
            raise SystemExit(f'{aba}: "{CAB_DATA}" na coluna {cd} (esperado {N_COLS_ANTES + 1}) -- nada foi salvo')
        corpo = lo.ListColumns(cd).DataBodyRange
        if corpo is not None:
            fl = fmt_local(wb, 'dd/mm/yyyy')                # o NumberFormat e lido na lingua local (dd/mm/aaaa)
            if str(corpo.Cells(1, 1).NumberFormatLocal) != fl or str(corpo.Cells(corpo.Rows.Count, 1).NumberFormatLocal) != fl:
                fmt_data(corpo, 'dd/mm/yyyy')
                MUDANCAS.append(f'{aba}: Data em dd/mm/aaaa')
            ok = True
            try:
                v = corpo.Validation
                ok = v.Type == 4 and str(v.ErrorMessage) == VAL_DATA_MSG
            except Exception:                          # noqa: BLE001
                ok = False
            if not ok:
                corpo.Validation.Delete()
                # xlValidateDate de 01/01/1990 (serial 32874) ate HOJE, como a janela (GravarCEQ recusa data futura).
                # A formula da validacao e lida na lingua da interface: o nome local do TODAY vem do proprio Excel.
                corpo.Validation.Add(4, 1, 1, '32874', '=' + nome_local_hoje(ws))
                corpo.Validation.ErrorTitle = 'Data do resultado'
                corpo.Validation.ErrorMessage = VAL_DATA_MSG
                corpo.Validation.ShowError = True
                MUDANCAS.append(f'{aba}: validação de data')
            # realce ambar da linha com analito e sem data (a fumaca confere pelo formato exibido)
            cf_txt = local_formula(ws, CF_SEM_DATA.format(c=col(cd)))
            tem = False
            for i in range(corpo.FormatConditions.Count, 0, -1):
                try:
                    f1 = str(corpo.FormatConditions(i).Formula1)
                except Exception:                      # noqa: BLE001
                    continue
                if norm(f1) == norm(cf_txt):
                    tem = True
                elif f'${col(cd)}' in f1 and '""' in f1 and '$D' in f1:
                    corpo.FormatConditions(i).Delete()   # regra antiga, com referencia relativa
            if not tem:
                fc = corpo.FormatConditions.Add(2, None, cf_txt)
                fc.Interior.Color = AMBAR_FUNDO
                MUDANCAS.append(f'{aba}: realce da linha sem data')
        # travas do corpo: digitacao destravada, formula travada
        if lo.DataBodyRange is not None:
            n_trava = 0
            for j in range(1, lo.ListColumns.Count + 1):
                rg = lo.ListColumns(j).DataBodyRange
                quer = not (j in COLS_DIGITACAO or j == cd)
                if rg.Locked != quer:                  # None = misto
                    rg.Locked = quer
                    n_trava += 1
            if n_trava:
                MUDANCAS.append(f'{aba}: travas do corpo ({n_trava} coluna(s))')
        # a ultima linha vazia
        if lo.ListRows.Count == 0 or linha_com_dado(lo, lo.DataBodyRange.Row + lo.ListRows.Count - 1, cd):
            r = acrescentar_linha(lo, cd)
            MUDANCAS.append(f'{aba}: linha vazia no fim (linha {r})')
        n_rep = reparar_formulas(lo, cd)
        if n_rep:
            MUDANCAS.append(f'{aba}: {n_rep} fórmula(s) com faixa deslocada (T52-1)')
        # Z3 sem as faixas de 5.000 linhas
        z3 = str(ws.Range('Z3').Formula)
        z3n = aplicar_faixas(z3, aba)
        if z3n != z3:
            if '5000' in z3n or '5001' in z3n:
                raise SystemExit(f'{aba}!Z3 com faixa fixa que este instalador nao conhece: {z3[:200]!r} -- nada foi salvo')
            ws.Range('Z3').Formula = z3n
            MUDANCAS.append(f'{aba}: Z3 sem o teto de 5.000 linhas')
        # Z5: resultados sem data
        z5 = (f'=IFERROR(SUMPRODUCT((LEN(INDEX({nome},0,4))>0)*(LEN(INDEX({nome},0,{cd}))=0)),0)&" {Z5_ROT}"')
        atual = str(ws.Range('Z5').Formula or '')
        if norm(atual) != norm(z5):
            if atual not in ('', None) and Z5_ROT not in atual:
                raise SystemExit(f'{aba}!Z5 ocupada: {atual!r} -- nada foi salvo')
            ws.Range('Z5').Formula = z5
            MUDANCAS.append(f'{aba}: Z5 conta os resultados sem data')


# ------------------------------------------------------------------ Hematologia: provedor por analito
def ref_ar(espec, chave):
    return f"INDEX('{espec}'!$AR$4:$AR$43,MATCH({chave},'{espec}'!$A$4:$A$43,0))"


def expr_prov(espec, r):
    """Provedor do analito da linha r. AR vazia (analito incluido depois da instalacao) ou analito fora da lista = CAP:
    o INDEX de celula vazia nao e erro, e sem o teste o vies ficava sem provedor (revisao de 04/12)."""
    x = ref_ar(espec, f'$A{r}')
    return f'IF(IFERROR({x},"")="","CAP",{x})'


def formula_m4(espec):
    """A mesma do mEstatistica.FormulaProvedorPainel (Hema), que o Painel.cls regrava depois de cada escolha."""
    x = ref_ar(espec, '$C$3')
    return f'=IF(IFERROR({x},"")="","CAP",{x})'


def provedor_hema(ex, wb):
    espec = ii.aba_espec(wb)
    s = wb.Worksheets(espec)
    e = wb.Worksheets('Estatística')
    p = wb.Worksheets('Painel')
    sep = wb.Application.International[5 - 1]
    r4 = str(e.Range('R4').Value or 'CAP').strip() or 'CAP'
    if r4 not in ('CAP', 'Controllab'):
        raise SystemExit(f'Estatística!R4 inesperado: {r4!r} -- nada foi salvo')
    # (a) coluna AR das especificacoes
    cab = str(s.Range('AR3').Value or '')
    if cab not in ('', 'Provedor EQA'):
        raise SystemExit(f'{espec}!AR3 ocupada: {cab!r} -- nada foi salvo')
    if cab == '':
        s.Range('AR3').Value = 'Provedor EQA'
        s.Range('AQ3').Copy()
        s.Range('AR3').PasteSpecial(-4122)            # xlPasteFormats: o cabecalho no estilo dos vizinhos
        wb.Application.CutCopyMode = False
        MUDANCAS.append(f'{espec}!AR3 "Provedor EQA"')
    nomes = s.Range('A4:A43').Value
    vals = s.Range('AR4:AR43').Value
    n_ar = 0
    for i in range(40):
        an = str(nomes[i][0] or '').strip()
        v = str(vals[i][0] or '').strip()
        if an and v not in ('CAP', 'Controllab'):
            if v:
                raise SystemExit(f'{espec}!AR{4 + i} inesperado: {v!r} -- nada foi salvo')
            s.Range(f'AR{4 + i}').Value = r4            # o provedor de antes: nenhum valor muda
            n_ar += 1
    if n_ar:
        MUDANCAS.append(f'{espec}!AR: {n_ar} analito(s) com o provedor de antes ({r4})')
    rg = s.Range('AR4:AR43')
    try:
        okv = rg.Validation.Type == 3
    except Exception:                                  # noqa: BLE001
        okv = False
    if not okv:
        rg.Validation.Delete()
        rg.Validation.Add(3, 1, 1, 'CAP' + sep + 'Controllab')
        MUDANCAS.append(f'{espec}!AR: lista CAP/Controllab')
    # (b) Estatistica: provedor da linha
    ult = e.Cells(e.Rows.Count, 1).End(-4162).Row
    fs = e.Range(e.Cells(14, 1), e.Cells(max(ult, 14), 60)).Formula
    n_f = 0
    for i, linha in enumerate(fs):
        r = 14 + i
        for j, f in enumerate(linha):
            f = str(f or '')
            if f.startswith('=') and re.search(r'\beqProvedor\b', f):
                e.Cells(r, j + 1).Formula = re.sub(r'\beqProvedor\b', expr_prov(espec, r), f)
                n_f += 1
    if n_f:
        MUDANCAS.append(f'Estatística: {n_f} fórmula(s) com o provedor do analito (coluna AR)')
    # (c) o R4 (eqProvedor) continua: resumo das rodadas (K5) e BI, como o da Bioquimica
    # (d) Painel M3/M4
    # M3:N3 e M4:N4 mescladas como na Bio (sem a mescla o rotulo saia cortado: qa_adr087 V02, 04/12)
    for c, quer in (('M3', '$M$3:$N$3'), ('M4', '$M$4:$N$4'), ('L3', '$L$3'), ('L4', '$L$4')):
        area = str(p.Range(c).MergeArea.Address)
        if area not in (quer, f'${c[0]}${c[1:]}'):
            raise SystemExit(f'Painel!{c} mesclada de outro jeito ({area}) -- nada foi salvo')
    for c in ('N3', 'N4'):
        if not p.Range(c).MergeCells and str(p.Range(c).Formula or '') != '':
            raise SystemExit(f'Painel!{c} ocupada: {p.Range(c).Formula!r} -- nada foi salvo')
    m3 = str(p.Range('M3').Value or '')
    if 'AvisoProvedorSemDados' in str(p.Range('M3').Formula or ''):   # ADR-108: rotulo com o aviso do provedor
        m3 = 'Controle externo (EQA)'
    if m3 not in ('', 'Controle externo (EQA)'):
        raise SystemExit(f'Painel!M3 ocupada: {m3!r} -- nada foi salvo')
    if m3 == '':
        p.Range('J3').Copy(p.Range('M3'))              # Copy(destino) nao mexe na selecao (o PasteSpecial deixava M3/M4 selecionada)
        wb.Application.CutCopyMode = False
        p.Range('M3').Value = 'Controle externo (EQA)'
        MUDANCAS.append('Painel M3 "Controle externo (EQA)"')
    f_m4 = formula_m4(espec)
    m4 = str(p.Range('M4').Formula or '')
    if norm(m4).replace("'", '') != norm(f_m4).replace("'", ''):      # o Excel tira as aspas do nome da aba
        if m4 not in ('', None) and 'AR$4' not in m4:
            raise SystemExit(f'Painel!M4 ocupada: {m4!r} -- nada foi salvo')
        p.Range('K4').Copy(p.Range('M4'))
        wb.Application.CutCopyMode = False
        p.Range('M4').Validation.Delete()              # a lista do K4 veio junto; a do provedor entra abaixo
        p.Range('M4').Formula = f_m4
        MUDANCAS.append('Painel M4 = provedor do analito')
    try:
        okv = p.Range('M4').Validation.Type == 3 and 'Controllab' in str(p.Range('M4').Validation.Formula1)
    except Exception:                                  # noqa: BLE001
        okv = False
    if not okv:
        p.Range('M4').Validation.Delete()
        p.Range('M4').Validation.Add(3, 1, 1, 'CAP' + sep + 'Controllab')
        MUDANCAS.append('Painel M4: lista CAP/Controllab')
    if p.Range('M4').Locked:
        p.Range('M4').Locked = False
        MUDANCAS.append('Painel M4 destravada')
    for faixa in ('M3:N3', 'M4:N4'):
        if not p.Range(faixa).MergeCells or str(p.Range(faixa).Cells(1, 1).MergeArea.Address) != str(p.Range(faixa).Address):
            p.Range(faixa).Merge()
            MUDANCAS.append(f'Painel {faixa} mesclada (como na Bio)')
        if p.Range(faixa).HorizontalAlignment != -4131:            # xlLeft, como na Bio
            p.Range(faixa).HorizontalAlignment = -4131
            MUDANCAS.append(f'Painel {faixa} alinhada a esquerda')


def usos_eqprovedor(wb):
    """Celulas (fora da Estatística R4) cuja formula ainda usa eqProvedor."""
    achados = []
    for ws in wb.Worksheets:
        try:
            c = ws.UsedRange.Find('eqProvedor', None, -4123, 2)     # xlFormulas, xlPart
        except Exception:                              # noqa: BLE001
            c = None
        if c is None:
            continue
        primeiro = c.Address
        while True:
            achados.append(f'{ws.Name}!{c.Address}')
            c = ws.UsedRange.FindNext(c)
            if c is None or c.Address == primeiro or len(achados) > 50:
                break
    return achados


def foto_estat(ex, wb):
    ex.xl.CalculateFull()
    ex.esperar()
    e = wb.Worksheets('Estatística')
    return [list(r) for r in e.Range('A14:AU133').Value2]


def iguais(a, b):
    dif = []
    for i, (la, lb) in enumerate(zip(a, b)):
        for j, (x, y) in enumerate(zip(la, lb)):
            if isinstance(x, float) and isinstance(y, float):
                if abs(x - y) > 1e-9 * max(1.0, abs(x)):
                    dif.append((14 + i, col(j + 1), x, y))
            elif x != y:
                dif.append((14 + i, col(j + 1), x, y))
    return dif


# ------------------------------------------------------------------ fumaca
def fumaca(ex, wb, hema, antes):
    nome = wb.Name
    comp = wb.VBProject.VBComponents('frmCEQ')
    dif = instalar_frm_inativar._diferencas(comp, ii.codigo(ceq_form_spec.FONTE_CODIGO), ceq_form_spec.FORM,
                                            ceq_form_spec.CONTROLES)
    if dif:
        raise SystemExit(f'fumaca: frmCEQ diferente da especificacao: {dif} -- nada foi salvo')
    for aba, (prov, tab) in ABAS_CEQ.items():
        ws, lo = tabela(wb, aba, tab)
        cd = col_data(lo)
        ult = lo.DataBodyRange.Row + lo.ListRows.Count - 1
        if lo.ListColumns.Count != N_COLS_ANTES + 1 or str(ws.Range('Z1').Value or '') != 'ESTADO DA CONSOLIDAÇÃO' \
                or not str(ws.Range('Z2').Formula or '').startswith('=') \
                or ex.xl.WorksheetFunction.CountA(ws.Range('AA1:AA5')):
            raise SystemExit(f'fumaca: {aba} tabela com {lo.ListColumns.Count} colunas ou painel Z1:Z5 fora do lugar '
                             f'(Z1={ws.Range("Z1").Value!r}) -- nada foi salvo')
        if linha_com_dado(lo, ult, cd):
            raise SystemExit(f'fumaca: {aba} sem linha vazia no fim -- nada foi salvo')
        # realce ambar pelo formato EXIBIDO: 1a e ultima linha com analito e sem data realcadas, a linha vazia do fim nao
        # (pega a regra deslocada uma linha para cima ou para baixo)
        r0 = lo.DataBodyRange.Row
        sem_data = [r for r in (r0, ult - 1) if r >= r0 and str(ws.Cells(r, 4).Value or '') != ''
                    and ws.Cells(r, cd).Value in (None, '')]
        ruins = [r for r in sem_data if int(ws.Cells(r, cd).DisplayFormat.Interior.Color) != AMBAR_FUNDO]
        if int(ws.Cells(ult, cd).DisplayFormat.Interior.Color) == AMBAR_FUNDO:
            ruins.append(ult)
        if ruins:
            raise SystemExit(f'fumaca: {aba} realce da linha sem data errado nas linhas {ruins} -- nada foi salvo')
        dist = formulas_distintas(lo, cd)
        if dist:
            raise SystemExit(f'fumaca: {aba} coluna(s) calculada(s) com mais de uma formula: '
                             f'{ {col(j): v[:3] for j, v in dist.items()} } -- nada foi salvo')
        trav = {j: bool(ws.Cells(ult, j).Locked) for j in range(1, lo.ListColumns.Count + 1)}
        erradas = [col(j) for j, t in trav.items() if t == (j in COLS_DIGITACAO or j == cd)]
        if erradas:
            raise SystemExit(f'fumaca: {aba} linha {ult} com travas erradas em {erradas} -- nada foi salvo')
        ex.xl.Calculate()
        log(f'   {aba}: Data na coluna {col(cd)}; última linha {ult} vazia; Z3 = {ws.Range("Z3").Value!r}; '
            f'Z5 = {ws.Range("Z5").Value!r}')
        if not str(ws.Range('Z5').Value or '').endswith(Z5_ROT) or isinstance(ws.Range('Z3').Value, int):
            raise SystemExit(f'fumaca: {aba} Z3/Z5 com erro -- nada foi salvo')
    u = ex.run(f"'{nome}'!mEQA.UltimaLinhaBase", teto=120)
    pend = ex.run(f"'{nome}'!mEQA.ConsolidacaoPendente", teto=120)
    log(f'   UltimaLinhaBase = {u}; ConsolidacaoPendente = {pend}')
    ok = ex.run(f"'{nome}'!mCEQForm.DataCEQ", '15/03/2026', True, teto=60)
    if not ok:
        raise SystemExit('fumaca: DataCEQ nao leu 15/03/2026 -- nada foi salvo')
    if hema:
        depois = foto_estat(ex, wb)
        d = iguais(antes, depois)
        if d:
            raise SystemExit(f'fumaca: a Estatística mudou com o provedor por analito: {d[:8]} -- nada foi salvo')
        log('   Estatística igual à de antes (A14:AU133)')
        usos = usos_eqprovedor(wb)
        ruins = [x for x in usos if x.startswith('Painel!') or
                 (x.startswith('Estatística!') and int(re.sub(r'\D', '', x.split('!')[1]) or 0) >= 14)]
        if ruins:
            raise SystemExit(f'fumaca: viés por analito ainda com eqProvedor (o provedor global): {ruins[:10]} -- nada foi salvo')
        log(f'   viés por analito sem eqProvedor; o global fica em {usos[:6]} (resumo das rodadas e BI, como na Bio)')


def main(produto, caminho, salvar=True):
    try:
        sys.stdout.reconfigure(errors='replace')
    except Exception:                                  # noqa: BLE001
        pass
    caminho = os.path.abspath(caminho)
    hema = not produto.startswith('Bio')
    ex = xlh.Excel()
    log(f'EXCEL_PID {ex.pid}')
    auto_exp = None
    try:
        wb = ex.abrir(caminho)
        if wb.ReadOnly:
            raise SystemExit(f'arquivo aberto SOMENTE LEITURA (outra instancia o segura): {caminho}')
        estrutura = bool(wb.ProtectStructure)
        foto = foto_protecao(wb)
        ii.desproteger_tudo(wb)
        ex.xl.EnableEvents = False
        # A tabela do CEQ passa a encostar no painel Z1:Z5: gravar em Z com a auto-expansao ligada puxaria a coluna Z para
        # dentro da tabela (visto em 04/12). Desligada so durante a instalacao; o valor do usuario volta no finally.
        auto_exp = ex.xl.AutoCorrect.AutoExpandListRange
        ex.xl.AutoCorrect.AutoExpandListRange = False
        antes = foto_estat(ex, wb) if hema else None
        log('1. janela frmCEQ (campo Data) e VBA de todas as fontes')
        if instalar_frm_inativar.criar_form(wb, log, nome='frmCEQ', fonte=ceq_form_spec.FONTE_CODIGO,
                                            form=ceq_form_spec.FORM, controles=ceq_form_spec.CONTROLES):
            MUDANCAS.append('frmCEQ (campo Data)')
        codigo_atual.instalar(ex, wb, produto, log)
        ex.xl.EnableEvents = False
        ex.xl.Calculation = -4135
        log('2. abas do CEQ: Data, travas, linha vazia, Z3 sem teto, Z5')
        abas_ceq(wb)
        if hema:
            log('3. Hematologia: provedor por analito (AR, Estatística, Painel M4)')
            provedor_hema(ex, wb)
        ex.xl.Calculation = -4105
        log('4. fumaca')
        fumaca(ex, wb, hema, antes)
        ex.xl.EnableEvents = False
        devolver_protecao(wb, foto)
        if estrutura:
            wb.Protect(ii.SENHA, True, False)
        log(f'MUDANCAS {len(MUDANCAS)}' + (': ' + '; '.join(MUDANCAS) if MUDANCAS else ''))
        if salvar:
            antes_m = os.path.getmtime(wb.FullName)
            wb.Save()
            if os.path.getmtime(wb.FullName) == antes_m:
                raise SystemExit('o Save nao chegou ao arquivo (data de gravacao igual) -- conferir')
            log('salvo')
    finally:
        if auto_exp is not None:
            try:
                ex.xl.AutoCorrect.AutoExpandListRange = auto_exp
            except Exception:                          # noqa: BLE001
                pass
        ex.fechar()


if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) < 2:
        raise SystemExit(__doc__)
    main(a[0], a[1], salvar='--sem-salvar' not in a)
