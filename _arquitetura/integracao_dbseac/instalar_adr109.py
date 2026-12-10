# -*- coding: utf-8 -*-
"""instalar_adr109.py -- ADR-109: "INSERIR TODOS"/"aplicar alvos" grava em lote CADASTRADO que ainda nao tem linha na
LotesStore (cria a linha vazia: mLotes.GarantirLinhaStore / LoteCadastrado; gancho em mAlvosRef). So VBA
(codigo_atual), sem mudar calculo, regra ou layout.  Uso: python instalar_adr109.py <produto> <arquivo.xlsm>
"""
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))
import instalar_integracao as ii  # noqa: E402,F401  (antes do xlh)
import xlh  # noqa: E402
import codigo_atual  # noqa: E402
from instalar_seguranca_usuarios import foto_protecao, devolver_protecao  # noqa: E402


def log(m):
    print(m, flush=True)


def main(produto, caminho):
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
        codigo_atual.instalar(ex, wb, produto, log)
        ex.xl.EnableEvents = False
        txt = wb.VBProject.VBComponents('mLotes').CodeModule
        corpo = txt.Lines(1, txt.CountOfLines)
        if 'Function GarantirLinhaStore' not in corpo or 'Function LoteCadastrado' not in corpo:
            raise SystemExit('mLotes sem as funcoes do ADR-109 -- nada foi salvo')
        devolver_protecao(wb, foto)
        if estrutura:
            wb.Protect(ii.SENHA, True, False)
        antes_m = os.path.getmtime(wb.FullName)
        wb.Save()
        if os.path.getmtime(wb.FullName) == antes_m:
            raise SystemExit('o Save nao chegou ao arquivo -- conferir')
        log('salvo')
    finally:
        ex.fechar()


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
