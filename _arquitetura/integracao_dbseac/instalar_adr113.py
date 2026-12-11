# -*- coding: utf-8 -*-
"""instalar_adr113.py -- ADR-113: profissionais registrados (Power Query do cadastro central) e Liberacao por corrida.

Uso: python instalar_adr113.py <produto> <arquivo.xlsm> [--central <QC_INI_cadastrar usuarios.xlsm>]

Idempotente. Passos:
  1. VBA inteiro da fonte (codigo_atual: mUsuariosCentral novo, mSeguranca, mLotes, modulo da aba Liberação);
  2. aba "Usuarios" (USUARIOS -- CONFIGURACAO DE ACESSO): TUDO apagado (dados, cores, botao, nomes cad*); a sessao
     (currentUser/currentPapel) vai para Cfg_Integracao!Z1:Z2; a aba passa a se chamar "Profissionais Registrados"
     (titulo completo na A1: o nome de aba do Excel tem no maximo 31 caracteres); aba Usuarios_Central removida;
  3. consulta Power Query PROFISSIONAIS carregada na tabela tblProfissionais (A4) + botao ATUALIZAR PROFISSIONAIS
     (na aba e na tela de login); primeira carga com o central (--central, senao CAMINHO_USUARIOS, senao a pasta do QC);
  4. aba Liberação: C:E INICIADO (nome completo | data e hora | assinatura), F:H FINALIZADO, I:J login (ocultas);
     libView = C4:J203; o aviso da lista vai para L1/L2; LiberStore: RUN da coluna 5 para a 9. PARA se houver
     assinatura gravada no layout antigo (nao ha como converter a imagem/texto com seguranca -- conferido: nenhuma);
  5. tela de login sem usuario pre-preenchido.
"""
import os
import shutil
import sys
import tempfile

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))
import instalar_integracao as ii  # noqa: E402,F401  (antes do xlh)
import xlh  # noqa: E402
import codigo_atual  # noqa: E402
import pqlib  # noqa: E402
from instalar_seguranca_usuarios import foto_protecao, devolver_protecao  # noqa: E402

ABA_OLD, ABA_NEW = 'Usuarios', 'Profissionais Registrados'
TITULO = 'PROFISSIONAIS REGISTRADOS NO GERENCIAMENTO DE DADOS DE CONTROLE DE QUALIDADE'
TAB, CONS = 'tblProfissionais', 'PROFISSIONAIS'
ARQ_CENTRAL = 'QC_INI_cadastrar usuários.xlsm'
LIB = 'Liberação'
CAB_LIB = ['Técnico — 1ª análise (nome completo)', 'Data e hora', 'Assinatura',
           'Analista — liberação oficial (nome completo)', 'Data e hora', 'Assinatura', 'login INICIADO', 'login FINALIZADO']
CAB_STORE = ['INI_NOME', 'INI_DATA_HORA', 'INI_ASSINATURA', 'FIM_NOME', 'FIM_DATA_HORA', 'FIM_ASSINATURA',
             'INI_LOGIN', 'FIM_LOGIN', 'RUN']
NLB = 200
MUD = []
SEM_CARGA = '--sem-carga' in sys.argv
CAMINHO_VAZIO = '--caminho-vazio' in sys.argv  # entregar.py: carga pelo central da producao, CAMINHO_USUARIOS fica vazio     # diagnostico: salva sem a primeira carga pelo VBA


def log(m):
    print(m, flush=True)


def nomes_wb(wb):
    return {n.Name: n for n in wb.Names}


def cfg_set(wb, chave, valor, so_se_falta=False):
    lo = pqlib.tabela(wb, 'tblConfigIntegracao')
    v = lo.DataBodyRange.Value
    for i, r in enumerate(v, 1):
        if str(r[0] or '').strip().upper() == chave:
            if not so_se_falta:
                lo.DataBodyRange.Cells(i, 2).Value = valor
            return str(r[1] or '')
    lr = lo.ListRows.Add()
    lr.Range.Cells(1, 1).Value = chave
    lr.Range.Cells(1, 2).Value = valor
    MUD.append(f'Cfg {chave}')
    return ''


def botao(ws, nome, texto, macro, left, top, w=190, h=28, cor=0x794E1F):
    if nome in [s.Name for s in ws.Shapes]:
        ws.Shapes(nome).Delete()
    b = ws.Shapes.AddShape(5, left, top, w, h)
    b.Name = nome
    b.TextFrame2.TextRange.Text = texto
    b.TextFrame2.TextRange.Font.Bold = True
    b.TextFrame2.TextRange.Font.Size = 10
    b.Fill.ForeColor.RGB = cor
    b.Line.Visible = False
    b.OnAction = macro
    b.Placement = 3
    return b


def passo_usuarios(ex, wb, central):
    abas = [w.Name for w in wb.Worksheets]
    nm = nomes_wb(wb)
    cfg = wb.Worksheets('Cfg_Integracao')
    # sessao: fora da aba que sera apagada
    for n, lin in (('currentUser', 1), ('currentPapel', 2)):
        if n not in nm:
            continue
        try:
            ok = nm[n].RefersToRange.Worksheet.Name == 'Cfg_Integracao' and nm[n].RefersToRange.Row == lin
        except Exception:
            ok = False
        if not ok:
            # R1C1 em ingles: o RefersTo em A1 foi gravado como texto regional (L1C26) e o nome deixou de responder
            nm[n].RefersToR1C1 = f"=Cfg_Integracao!R{lin}C26"
            assert nm[n].RefersToRange.Address == f'$Z${lin}', nm[n].RefersTo
            MUD.append(f'{n} -> Cfg_Integracao!Z{lin}')
    cfg.Range('Y1').Value = 'sessão (ADR-113):'
    cfg.Range('Z1:Z2').ClearContents()
    if ABA_OLD in abas:
        ws = wb.Worksheets(ABA_OLD)
        for n in ('cadLogin', 'cadNome', 'cadSenha', 'cadPapel', 'cadMsg'):
            if n in nm:
                nm[n].Delete()
        for s in [s.Name for s in ws.Shapes]:
            ws.Shapes(s).Delete()
        ws.Cells.Clear()
        ws.Cells.ColumnWidth = 8.43
        ws.Columns.Hidden = False
        ws.Rows.Hidden = False
        ws.Cells.RowHeight = 15
        ws.Name = ABA_NEW
        MUD.append('aba Usuarios apagada e renomeada')
    ws = wb.Worksheets(ABA_NEW)
    if 'Usuarios_Central' in [w.Name for w in wb.Worksheets]:
        uc = wb.Worksheets('Usuarios_Central')
        uc.Visible = -1
        ex.xl.DisplayAlerts = False
        uc.Delete()
        MUD.append('aba Usuarios_Central removida')
    ws.Range('A1').Value = TITULO
    ws.Range('A1').Font.Bold = True
    ws.Range('A1').Font.Size = 14
    ws.Range('A3').Value = ('Só leitura. Cadastro, troca de senha e imagem da assinatura: no arquivo '
                            f'{ARQ_CENTRAL} (tabela tb_registro_usuários). Depois, clique em ATUALIZAR PROFISSIONAIS.')
    ws.Range('A3').Font.Italic = True
    ws.Range('A3').Font.Color = 0x606060
    # Power Query
    wb.Queries.FastCombine = True
    pqlib.gravar_query(wb, CONS, pqlib.m_de(CONS), 'ADR-113: profissionais registrados (cadastro central)')
    cfg_set(wb, 'CAMINHO_USUARIOS', '', so_se_falta=True)
    tmp = os.path.join(tempfile.gettempdir(), 'qcini_profissionais_instalador.xlsm')
    shutil.copy2(central, tmp)
    cfg_set(wb, 'USUARIOS_LEITURA', tmp)
    lo = pqlib.tabela(wb, TAB)
    if lo is None:
        lo, t = pqlib.carregar_em_tabela(ws, CONS, TAB, 'A4')
        lo.TableStyle = 'TableStyleLight1'
        MUD.append('tblProfissionais')
    for col, w in zip('ABCDEFG', (36, 20, 26, 10, 26, 22, 12)):
        ws.Columns(col).ColumnWidth = w
    ws.Columns('D').Hidden = True                     # SENHA_HASH: guardada, nunca exibida (ADR-059 S02)
    ws.Columns('D').FormulaHidden = True
    botao(ws, 'btnAtualizarProf', 'ATUALIZAR PROFISSIONAIS', 'mUsuariosCentral.BotaoAtualizarProfissionais',
          ws.Range('I1').Left, ws.Range('I1').Top + 2)
    # Login: botao e campo de usuario limpo
    lg = wb.Worksheets('Login')
    bl = lg.Shapes('btnLogin')
    botao(lg, 'btnAtualizarProf', 'ATUALIZAR PROFISSIONAIS', 'mUsuariosCentral.BotaoAtualizarProfissionais',
          bl.Left - 40, bl.Top + bl.Height + 10, w=bl.Width + 80, h=24, cor=0x7F7F7F)
    if 'loginUser' in nm:
        nm['loginUser'].RefersToRange.Value = ''
    for r in range(18, 26):
        c = lg.Range(f'C{r}')
        if 'QCINI' in str(c.Value or ''):
            c.Value = ('Use o login e a senha do cadastro de profissionais. Cadastro novo ou senha trocada: '
                       'clique em ATUALIZAR PROFISSIONAIS.')
            MUD.append(f'Login!C{r} (dica sem o usuario local)')
    return tmp


def passo_liberacao(wb):
    lb, st = wb.Worksheets(LIB), wb.Worksheets('LiberStore')
    nm = nomes_wb(wb)
    ref = nm['libView'].RefersTo
    if ref.endswith('$C$4:$F$203'):
        # layout antigo: nenhuma assinatura pode existir (conferido); se houver, PARA
        v = lb.Range('C4:F203').Value
        if any(any(x not in (None, '') for x in r) for r in v):
            raise SystemExit('Liberação com assinaturas no layout antigo -- nada foi salvo (converter antes)')
        ult = st.UsedRange.Row + st.UsedRange.Rows.Count - 1
        if ult >= 2:
            v = st.Range(f'A2:D{ult}').Value
            if any(any(x not in (None, '') for x in r) for r in v):
                raise SystemExit('LiberStore com assinaturas no layout antigo -- nada foi salvo')
            runs = st.Range(f'E2:E{ult}').Value
            st.Range(f'A2:I{ult}').ClearContents()
            st.Range(f'I2:I{ult}').Value = runs
        st.Range('A1:I1').Value = tuple(CAB_STORE)
        # aviso da lista (H1:J1 / H2) -> L1 / L2
        f1 = lb.Range('H1').Formula
        lb.Range('H1:J1').UnMerge()
        lb.Range('H1:J2').Clear()
        lb.Range('L1').Formula = f1
        lb.Range('L1:O1').Merge()
        lb.Range('L1').Font.Bold = True
        lb.Range('L2').Font.Color = 0x0000C0
        lb.Range('L2').WrapText = False
        # cabecalho e corpo C:J
        lb.Range('C3').Copy(lb.Range('D3:J3'))
        lb.Range('C4:C203').Copy(lb.Range('D4:J203'))
        lb.Range('C4:J203').ClearContents()
        nm['libView'].RefersToR1C1 = f"='{LIB}'!R4C3:R203C10"      # R1C1: o A1 por automacao vira texto regional
        assert nm['libView'].RefersToRange.Address == '$C$4:$J$203', nm['libView'].RefersTo
        MUD.append('Liberação C:J + LiberStore RUN na coluna 9')
    try:
        ok = nm['libView'].RefersToRange.Address == '$C$4:$J$203'
    except Exception:                                                   # noqa: BLE001  (nome gravado em A1 nao resolve)
        ok = False
    if not ok:
        nm['libView'].RefersToR1C1 = f"='{LIB}'!R4C3:R203C10"
        assert nm['libView'].RefersToRange.Address == '$C$4:$J$203', nm['libView'].RefersTo
        MUD.append('libView reparado (R1C1)')
    lb.Range('C3:J3').Value = tuple(CAB_LIB)
    lb.Range('C3:J3').WrapText = True
    for col, w in zip('CDEFGH', (30, 18, 24, 30, 18, 24)):
        lb.Columns(col).ColumnWidth = w
    ano = str(lb.Application.International[18] or 'y')      # xlYearCode: por esta automacao 'yyyy' viraria texto
    for c in ('D4:D203', 'G4:G203'):
        lb.Range(c).NumberFormatLocal = 'dd/mm/yyyy hh:mm:ss'.replace('y', ano)
    lb.Range('C4:H203').VerticalAlignment = -4108
    for c in ('C4:C203', 'F4:F203'):
        lb.Range(c).WrapText = True
    lb.Columns('I:J').Hidden = True
    lb.Range('I4:J203').NumberFormat = '@'                 # login so com digitos nao perde o zero a esquerda
    st.Range('G:H').NumberFormat = '@'
    try:
        lb.Range('A2').MergeArea.UnMerge()
    except Exception:
        pass
    lb.Range('A2').Value = ('Duplo clique na linha da corrida: em C:E o técnico assina o INICIADO (1ª análise); em F:H o '
                            'analista assina o FINALIZADO (liberação oficial). Login e senha do cadastro de profissionais.')
    lb.Range('A2:H2').Merge()


def painel_reancorar(wb):
    """Graficos do Painel que comecam DENTRO de uma linha preenchida (o N3 da Hema, encaixe numa tela do laboratorio
    em 10-11/12/2026) descem para o inicio da linha seguinte; a faixa ate o fim do ultimo grafico e repartida igual."""
    ws = wb.Worksheets('Painel')
    cos = sorted([co for co in ws.ChartObjects()], key=lambda c: c.Index)
    if not cos:
        return
    prim = min(cos, key=lambda c: c.Top)
    r = prim.TopLeftCell.Row
    if not (ws.Rows(r).Top < prim.Top - 1.5 and any(str(v or '').strip() for v in ws.Range(ws.Cells(r, 1), ws.Cells(r, 21)).Value[0])):
        return
    vao = 8.0
    topo = ws.Rows(r + 1).Top
    ult = max(cos, key=lambda c: c.Top)
    passo = (ult.Top + ult.Height + vao - topo) / len(cos)
    for i, co in enumerate(cos):
        co.Top = topo + i * passo
        co.Height = passo - vao
    MUD.append(f'Painel: graficos reancorados na linha {r + 1} (estavam sobre a linha {r})')


def main(produto, caminho, central=None):
    caminho = os.path.abspath(caminho)
    if not central:
        central = os.path.join(os.path.dirname(caminho), ARQ_CENTRAL)
    if not os.path.exists(central):
        raise SystemExit(f'cadastro central nao encontrado: {central} (use --central)')
    ex = xlh.Excel()
    log(f'EXCEL_PID {ex.pid}')
    tmp = None
    try:
        wb = ex.abrir(caminho)
        if wb.ReadOnly:
            raise SystemExit(f'arquivo aberto SOMENTE LEITURA: {caminho}')
        estrutura = bool(wb.ProtectStructure)
        foto = foto_protecao(wb)
        protegeu_us = foto.get(ABA_OLD, foto.get(ABA_NEW))
        ii.desproteger_tudo(wb)
        ex.xl.EnableEvents = False
        codigo_atual.instalar(ex, wb, produto, log)
        ex.xl.EnableEvents = False
        log('1. VBA instalado')
        tmp = passo_usuarios(ex, wb, central)
        log('2/3. Profissionais Registrados + PROFISSIONAIS')
        passo_liberacao(wb)
        log('4. Liberação por corrida')
        painel_reancorar(wb)
        # primeira carga completa (com as imagens), como o botao faz
        padrao = os.path.join(os.path.dirname(caminho), ARQ_CENTRAL)
        if os.path.normcase(os.path.abspath(central)) != os.path.normcase(padrao):
            cfg_set(wb, 'CAMINHO_USUARIOS', os.path.abspath(central))     # copia de teste / central em outra pasta
            log(f'   CAMINHO_USUARIOS = {os.path.abspath(central)}')
        r = 'OK|(sem carga)' if SEM_CARGA else str(ex.run(f"'{wb.Name}'!mUsuariosCentral.AtualizarProfissionais"))
        if not r.startswith('OK|'):
            raise SystemExit(f'primeira carga dos profissionais falhou: {r[:300]} -- nada foi salvo')
        log(f'   AtualizarProfissionais: {r[:120]}')
        if CAMINHO_VAZIO:                       # entrega: o QC vai para a pasta do central -> "mesma pasta" (sem caminho da maquina)
            cfg_set(wb, 'CAMINHO_USUARIOS', '')
            log('   CAMINHO_USUARIOS vazio (= a pasta do QC na producao)')
        foto.pop(ABA_OLD, None)
        foto.pop('Usuarios_Central', None)
        if protegeu_us:
            foto[ABA_NEW] = protegeu_us
        devolver_protecao(wb, foto)
        if estrutura:
            wb.Protect(ii.SENHA, True, False)
        antes_m = os.path.getmtime(wb.FullName)
        wb.Save()
        if os.path.getmtime(wb.FullName) == antes_m:
            raise SystemExit('o Save nao chegou ao arquivo -- conferir')
        log(f'MUDANCAS {len(MUD)}: ' + '; '.join(MUD))
        log('salvo')
    finally:
        ex.fechar()
        if tmp and os.path.exists(tmp):
            os.remove(tmp)


if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) < 2:
        raise SystemExit(__doc__)
    c = a[a.index('--central') + 1] if '--central' in a else None
    main(a[0], a[1], c)
