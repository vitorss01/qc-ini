# -*- coding: utf-8 -*-
"""instalar_adr114.py -- ADR-114 (11/12/2026, pedidos do usuario): lote "QC não monitorado por esse sistema",
Insatisfatorio rosa claro no Painel e "fica no Painel" depois do Salvar da janela de inativar.

Uso:  python instalar_adr114.py <Bioquimica|Hematologia> <arquivo.xlsm> [--sem-salvar]

Idempotente (a 2a execucao registra 0 mudancas de layout). Passos:
  1. todo o VBA atual das fontes (codigo_atual.py): mLotes (NaoMonitorado, LotesSemValidade sem os lotes marcados,
     NaoMonitoradoEditado), Configuracao.cls (G26:G125 -> NaoMonitoradoEditado), mUI (GuardarVista/VoltarVista no
     InativarPontoUI); EXIGE compilacao;
  2. Configuração: G25 "QC não monitorado por esse sistema" (estilo do D25, quebra de linha, linha 25 mais alta),
     G26:G125 lista "X" (ou vazio), centralizada, destravada; AE oculta = sombra da marca (trilha so na mudanca).
     Aborta se G25:G125 ou AE25:AE125 tiver conteudo alheio;
  3. fumaca: marcar X num lote do cadastro tira o lote do LotesSemValidade; desmarcar devolve (a celula volta ao que
     era); travas (G26 livre; G25/C26 travadas);
  4. devolve a protecao como estava e salva com os eventos desligados. Qualquer falha para ANTES de salvar.
A cor do Insatisfatorio no Painel e instalada pelo instalar_adr101.py (PAINEL_INSATISF), que ja roda na cadeia.
"""
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))
import xlh  # noqa: E402
import instalar_integracao as ii  # noqa: E402
import codigo_atual  # noqa: E402
from instalar_seguranca_usuarios import foto_protecao, devolver_protecao  # noqa: E402

MUDANCAS = []
CFG = 'Configuração'
R0, R1, C_LOTE, C_VAL, C_NM, C_SOMBRA = 26, 125, 3, 4, 7, 31
TITULO = 'QC não monitorado por esse sistema'
MSG = ('Marque X para o sistema parar de cobrar a data de validade deste lote (sem mensagens no login e no ATUALIZAR). '
       'Os resultados do lote continuam no Painel, no LJ e no Westgard. Fica registrado na trilha.')


def log(m):
    print(m, flush=True)


def coluna(wb):
    ws = wb.Worksheets(CFG)
    g25 = str(ws.Range('G25').Value or '')
    if g25 != TITULO:
        alheio = [ws.Cells(r, C_NM).Address for r in range(25, R1 + 1) if ws.Cells(r, C_NM).Formula not in (None, '')]
        if alheio:
            raise SystemExit(f'{CFG}!G25:G125 ocupada por outro conteudo ({alheio[:5]}) -- nada foi salvo')
        ws.Range('G25').Value = TITULO
        MUDANCAS.append(f'{CFG} G25 "{TITULO}"')
    h = ws.Range('G25')
    h.Font.Bold = ws.Range('D25').Font.Bold
    h.Interior.Color = ws.Range('D25').Interior.Color
    h.Font.Color = ws.Range('D25').Font.Color
    h.WrapText = True
    h.HorizontalAlignment = -4108                        # xlCenter
    h.VerticalAlignment = -4108
    h.Locked = True
    if ws.Columns(C_NM).ColumnWidth < 14:
        ws.Columns(C_NM).ColumnWidth = 16
        MUDANCAS.append(f'{CFG} coluna G largura 16')
    if ws.Rows(25).RowHeight < 45:                       # 16 de largura: a frase cabe em 3 linhas
        ws.Rows(25).RowHeight = 48
        MUDANCAS.append(f'{CFG} linha 25 altura 48')
    corpo = ws.Range(ws.Cells(R0, C_NM), ws.Cells(R1, C_NM))
    corpo.Locked = False
    # AE (oculta) = a marca registrada: o "antes" da trilha (so muda de estado gera evento). Livre ou so com X.
    alheio = [ws.Cells(r, C_SOMBRA).Address for r in range(25, R1 + 1)
              if ws.Cells(r, C_SOMBRA).Formula not in (None, '', 'X')]
    if alheio:
        raise SystemExit(f'{CFG}!AE25:AE125 ocupada por outro conteudo ({alheio[:5]}) -- nada foi salvo')
    for r in range(R0, R1 + 1):
        g = 'X' if str(ws.Cells(r, C_NM).Value or '').strip().upper() == 'X' else None
        if (ws.Cells(r, C_SOMBRA).Value or None) != g:
            ws.Cells(r, C_SOMBRA).Value = g
    if not ws.Columns(C_SOMBRA).Hidden:
        ws.Columns(C_SOMBRA).Hidden = True
        MUDANCAS.append(f'{CFG} AE oculta (sombra da coluna G)')
    corpo.HorizontalAlignment = -4108
    atual = None
    try:
        atual = str(corpo.Cells(1, 1).Validation.Formula1)
    except Exception:                                   # noqa: BLE001 -- sem validacao
        pass
    if atual != 'X':
        corpo.Validation.Delete()
        corpo.Validation.Add(3, 1, 1, 'X')               # xlValidateList, xlValidAlertStop, xlBetween
        corpo.Validation.IgnoreBlank = True
        corpo.Validation.InCellDropdown = True
        corpo.Validation.InputTitle = 'QC não monitorado'
        corpo.Validation.InputMessage = MSG
        corpo.Validation.ErrorTitle = 'Só X ou vazio'
        corpo.Validation.ErrorMessage = 'Escolha X (QC não monitorado por esse sistema) ou deixe vazio.'
        MUDANCAS.append(f'{CFG} G26:G125 lista X')


def fumaca(ex, wb):
    ws = wb.Worksheets(CFG)
    nome = wb.Name
    linha = None
    for r in range(R0, R1 + 1):                          # um lote do cadastro sem marca (de preferencia sem validade)
        if str(ws.Cells(r, C_LOTE).Value or '').strip() and not str(ws.Cells(r, C_NM).Value or '').strip():
            if linha is None or ws.Cells(r, C_VAL).Value in (None, ''):
                linha = r
                if ws.Cells(r, C_VAL).Value in (None, ''):
                    break
    if linha is None:
        log('   fumaca: cadastro sem lote desmarcado -- so as travas')
    else:
        lote = str(ws.Cells(linha, C_LOTE).Value).strip()
        if isinstance(ws.Cells(linha, C_LOTE).Value, float):
            lote = str(int(ws.Cells(linha, C_LOTE).Value))
        val0 = ws.Cells(linha, C_VAL).Formula
        ws.Cells(linha, C_VAL).Value = None              # sem validade: tem de aparecer no aviso
        try:
            antes = str(ex.run(f"'{nome}'!mLotes.LotesSemValidade", teto=60))
            ws.Cells(linha, C_NM).Value = 'X'
            marc = str(ex.run(f"'{nome}'!mLotes.LotesSemValidade", teto=60))
            ws.Cells(linha, C_NM).Value = None
            depois = str(ex.run(f"'{nome}'!mLotes.LotesSemValidade", teto=60))
        finally:
            ws.Cells(linha, C_NM).Value = None
            ws.Cells(linha, C_SOMBRA).Value = None
            ws.Cells(linha, C_VAL).Formula = val0
        na = lambda s: s.split('|', 1)[1].split(';') if '|' in s else []   # noqa: E731
        if lote not in na(antes) or lote in na(marc) or lote not in na(depois) \
                or int(marc.split('|')[0]) != int(antes.split('|')[0]) - 1:
            raise SystemExit(f'fumaca: LotesSemValidade nao respeita a marca do lote {lote} '
                             f'({antes[:80]!r} / {marc[:80]!r} / {depois[:80]!r}) -- nada foi salvo')
        log(f'   ok: lote {lote} marcado sai do aviso de validade e volta ao desmarcar')
    if ws.Range('G26').Locked is not False or ws.Range('G125').Locked is not False \
            or ws.Range('G25').Locked is not True or ws.Range('C26').Locked is not True:
        raise SystemExit('fumaca: travas da Configuração erradas (G26:G125 livre, G25/C26 travadas) -- nada foi salvo')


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
            raise SystemExit(f'arquivo aberto SOMENTE LEITURA (outra instancia o segura): {caminho}')
        estrutura = bool(wb.ProtectStructure)
        foto = foto_protecao(wb)
        ii.desproteger_tudo(wb)
        ex.xl.EnableEvents = False
        log('1. VBA (todo o codigo atual das fontes: codigo_atual.py)')
        codigo_atual.instalar(ex, wb, produto, log)
        ex.xl.EnableEvents = False
        log('2. Configuração: coluna G "QC não monitorado por esse sistema"')
        coluna(wb)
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
