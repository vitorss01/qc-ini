# -*- coding: utf-8 -*-
"""ADR-108: troca a senha de protecao das abas e da estrutura de um .xlsm (copia) para a senha de senha_abas.SENHA.

Uso: python rechavear_senha.py <arquivo.xlsm>

Desprotege com qualquer senha aceita (nova ou antiga) e protege de novo com a nova, mantendo as opcoes de cada aba
(desenhos, cenarios, formatar, filtrar, tabela dinamica...). Idempotente: arquivo ja na senha nova = 0 mudanca (nao salva).
Nao toca no VBA (o instalador leva o VBA com a mesma senha). Nunca imprime senha. Encerra so o Excel que abriu.
"""
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))
import xlh  # noqa: E402
import senha_abas as sa  # noqa: E402


def main(caminho):
    # 1a passada: troca; a conferencia final desprotege, entao reabrimos para proteger e salvar limpo
    ex = xlh.Excel()
    print(f'EXCEL_PID {ex.pid}', flush=True)
    try:
        ex.xl.EnableEvents = False
        wb = ex.abrir(caminho)
        if wb.ReadOnly:
            raise SystemExit('arquivo somente leitura: ' + caminho)
        mud = _trocar(wb)
        falhas = _conferir(wb)
        if falhas:
            raise SystemExit('conferencia falhou (nada salvo): ' + ', '.join(falhas))
        if mud:
            wb.Save()
        print(f'RECHAVEAR {mud} objeto(s) trocado(s) para a senha nova; conferido; {"salvo" if mud else "nada a salvar"}',
              flush=True)
    finally:
        ex.fechar()


OPCOES = ('AllowFormattingCells', 'AllowFormattingColumns', 'AllowFormattingRows', 'AllowInsertingColumns',
          'AllowInsertingRows', 'AllowInsertingHyperlinks', 'AllowDeletingColumns', 'AllowDeletingRows',
          'AllowSorting', 'AllowFiltering', 'AllowUsingPivotTables')


def _estado(ws):
    p = ws.Protection
    return (bool(ws.ProtectDrawingObjects), bool(ws.ProtectContents), bool(ws.ProtectScenarios),
            tuple(bool(getattr(p, o)) for o in OPCOES))


def _trocar(wb):
    mud = 0
    if wb.ProtectStructure:
        try:
            wb.Unprotect(sa.SENHA)
            wb.Protect(sa.SENHA, True, False)
        except Exception:
            if sa.desproteger(wb) is None:
                raise SystemExit('estrutura: nenhuma senha aceita abriu -- nada salvo')
            wb.Protect(sa.SENHA, True, False)
            mud += 1
    for ws in wb.Worksheets:
        d, c, s, op = _estado(ws)
        if not (d or c or s):
            continue
        sel = ws.EnableSelection
        usou = sa.desproteger(ws)
        if usou is None:
            raise SystemExit(f'aba {ws.Name}: nenhuma senha aceita abriu -- nada salvo')
        ws.Protect(sa.SENHA, d, c, s, False, *op)
        ws.EnableSelection = sel
        if usou != sa.SENHA:
            mud += 1
        if _estado(ws) != (d, c, s, op):
            raise SystemExit(f'aba {ws.Name}: opcoes de protecao mudaram -- nada salvo')
    return mud


def _conferir(wb):
    """Cada aba protegida e a estrutura recusam a senha antiga (se houver) e aceitam a nova -- sem deixar nada aberto."""
    falhas = []
    for ws in wb.Worksheets:
        d, c, s, op = _estado(ws)
        if not (d or c or s):
            continue
        sel = ws.EnableSelection
        if sa.SENHA_ANTIGA and sa.SENHA_ANTIGA != sa.SENHA:
            try:
                ws.Unprotect(sa.SENHA_ANTIGA)
                falhas.append(ws.Name + ' (abre com a antiga)')
            except Exception:
                pass
        try:
            ws.Unprotect(sa.SENHA)
        except Exception:
            falhas.append(ws.Name + ' (nao abre com a nova)')
            continue
        ws.Protect(sa.SENHA, d, c, s, False, *op)
        ws.EnableSelection = sel
    if wb.ProtectStructure:
        try:
            wb.Unprotect(sa.SENHA)
            wb.Protect(sa.SENHA, True, False)
        except Exception:
            falhas.append('estrutura (nao abre com a nova)')
    return falhas


if __name__ == '__main__':
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    main(os.path.abspath(sys.argv[1]))
