# -*- coding: utf-8 -*-
"""instalar_adr115.py -- ADR-115 (11/12/2026, pedidos do usuario):
  a. Media/DP do lote (botoes da secao de alvos do Painel): grava e CONTINUA no Painel (mAlvosRef -> mUI.Guardar/VoltarVista);
  b. alerta de Westgard nos graficos: serie "Violação" com miolo AMARELO e contorno PRETO;
  c. materiais: Bio = SORO, URINA, SANGUE, FLUIDO BIOLÓGICO (SANGUE e FLUIDO entram no de/para com os mesmos analitos
     do SORO -- o lote nao sai do catalogo); Hema = SANGUE TOTAL + FLUIDO BIOLÓGICO (de/para curinga: so a lista, por
     MATERIAIS_EXTRAS na tblConfigIntegracao);
  d. Bio: colunas A e N do Painel mais largas (o texto cabia so em parte).

Uso:  python instalar_adr115.py <Bioquimica|Hematologia> <arquivo.xlsm> [--sem-salvar]
Idempotente. Qualquer falha para ANTES de salvar.
"""
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))
import xlh  # noqa: E402
import pqlib  # noqa: E402
import instalar_integracao as ii  # noqa: E402
import codigo_atual  # noqa: E402
import instalar_adr099 as a099  # noqa: E402
from instalar_seguranca_usuarios import foto_protecao, devolver_protecao  # noqa: E402

MUD = []
AMARELO, PRETO = 0x00FFFF, 0x000000          # BGR do COM: RGB(255,255,0) / RGB(0,0,0)
FLUIDO = 'FLUIDO BIOLÓGICO'
NOVAS_BIO = ['SANGUE', FLUIDO]
LARG_BIO = {1: 30, 14: 22}                   # coluna -> largura minima (A, N)


def log(m):
    print(m, flush=True)


def westgard(wb):
    n = 0
    for ws in wb.Worksheets:
        for co in ws.ChartObjects():
            sc = co.Chart.SeriesCollection()
            for i in range(1, sc.Count + 1):
                s = sc.Item(i)
                try:
                    nome = str(s.Name)
                except Exception:                    # noqa: BLE001
                    continue
                if not nome.upper().startswith('VIOLA'):
                    continue
                if s.MarkerBackgroundColor != AMARELO or s.MarkerForegroundColor != PRETO:
                    s.MarkerBackgroundColor = AMARELO
                    s.MarkerForegroundColor = PRETO
                    n += 1
    if n:
        MUD.append(f'Westgard: {n} serie(s) "Violação" amarelo/preto')
    return n


def conferir_westgard(wb):
    ruins, achou = [], 0
    for ws in wb.Worksheets:
        for co in ws.ChartObjects():
            sc = co.Chart.SeriesCollection()
            for i in range(1, sc.Count + 1):
                s = sc.Item(i)
                try:
                    if str(s.Name).upper().startswith('VIOLA'):
                        achou += 1
                        if s.MarkerBackgroundColor != AMARELO or s.MarkerForegroundColor != PRETO:
                            ruins.append(f'{ws.Name}/{co.Name}')
                except Exception:                    # noqa: BLE001
                    pass
    if not achou or ruins:
        raise SystemExit(f'fumaca: series Violação {achou}, fora do padrao {ruins[:5]} -- nada foi salvo')
    log(f'   ok: {achou} serie(s) Violação amarelo/preto')


def cfg_set(wb, chave, valor):
    lo = pqlib.tabela(wb, 'tblConfigIntegracao')
    v = lo.DataBodyRange.Value
    for i, r in enumerate(v, 1):
        if str(r[0] or '').strip().upper() == chave:
            if str(r[1] or '') != valor:
                lo.DataBodyRange.Cells(i, 2).Value = valor
                MUD.append(f'Cfg {chave}={valor}')
            return
    lr = lo.ListRows.Add()
    lr.Range.Cells(1, 1).Value = chave
    lr.Range.Cells(1, 2).Value = valor
    MUD.append(f'Cfg {chave}={valor}')


def materiais(wb, produto):
    if produto == 'Hematologia':
        cfg_set(wb, 'MATERIAIS_EXTRAS', FLUIDO)
        return
    lo = pqlib.tabela(wb, 'tblDeParaAnalitos')
    cab = [str(c.Value) for c in lo.HeaderRowRange.Cells]
    im = cab.index('MATRIZ')
    linhas = [list(r) for r in lo.DataBodyRange.Value]
    tem = {(str(r[im] or '').upper(), str(r[cab.index('ANALITO_ORIGEM')] or '').upper()) for r in linhas}
    soro = [r for r in linhas if str(r[im] or '').upper() == 'SORO']
    if not soro:
        raise SystemExit('de/para sem linhas SORO -- nada foi salvo')
    novas = 0
    for mz in NOVAS_BIO:
        for r in soro:
            if (mz, str(r[cab.index('ANALITO_ORIGEM')] or '').upper()) in tem:
                continue
            lr = lo.ListRows.Add()
            for j, v in enumerate(r, 1):
                lr.Range.Cells(1, j).Value = v
            lr.Range.Cells(1, im + 1).Value = mz
            novas += 1
    if novas:
        MUD.append(f'de/para: +{novas} linhas ({", ".join(NOVAS_BIO)} = analitos do SORO)')


def conferir_materiais(ex, wb, produto):
    s = str(ex.run(f"'{wb.Name}'!mMaterialLote.MatrizesPermitidas", teto=60)).upper()
    quer = ['SORO', 'URINA', 'SANGUE', FLUIDO] if produto == 'Bioquimica' else ['SANGUE TOTAL', FLUIDO]
    lista = s.split(';')
    falta = [m for m in quer if m not in lista]
    if falta:
        raise SystemExit(f'fumaca: materiais permitidos {lista} sem {falta} -- nada foi salvo')
    log(f'   ok: materiais {lista}')


def conferir_lista(ex, wb, produto):
    f1 = str(wb.Worksheets('Configuração').Range('F26').Validation.Formula1).upper()
    if FLUIDO not in f1 or (produto == 'Bioquimica' and 'SANGUE' not in f1):
        raise SystemExit(f'fumaca: lista do Material sem os novos ({f1}) -- nada foi salvo')
    log(f'   ok: lista do Material {f1}')


def colunas_bio(wb):
    ws = wb.Worksheets('Painel')
    for c, w in LARG_BIO.items():
        if ws.Columns(c).ColumnWidth < w:
            ws.Columns(c).ColumnWidth = w
            MUD.append(f'Painel coluna {c} largura {w}')


def main(produto, caminho, salvar=True):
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
            raise SystemExit(f'arquivo aberto SOMENTE LEITURA: {caminho}')
        estrutura = bool(wb.ProtectStructure)
        foto = foto_protecao(wb)
        ii.desproteger_tudo(wb)
        ex.xl.EnableEvents = False
        log('1. VBA (codigo_atual.py)')
        codigo_atual.instalar(ex, wb, produto, log)
        ex.xl.EnableEvents = False
        log('2. Westgard: Violação amarelo/preto')
        westgard(wb)
        conferir_westgard(wb)
        log('3. materiais')
        materiais(wb, produto)
        conferir_materiais(ex, wb, produto)
        a099.coluna(wb, ex)                      # lista suspensa da Configuração!F26:F125 com os materiais novos
        conferir_lista(ex, wb, produto)
        if produto == 'Bioquimica':
            log('4. Painel: colunas A e N')
            colunas_bio(wb)
        ex.xl.EnableEvents = False
        devolver_protecao(wb, foto)
        if estrutura:
            wb.Protect(ii.SENHA, True, False)
        log(f'MUDANCAS {len(MUD)}' + (': ' + '; '.join(MUD) if MUD else ''))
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
