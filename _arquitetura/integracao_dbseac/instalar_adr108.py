# -*- coding: utf-8 -*-
"""ADR-108: mapa do CEQ sincronizado com o cadastro de analitos e aviso do provedor no Painel (Bioquimica e Hematologia).

Uso: python instalar_adr108.py <Bioquimica|Hematologia> <copia.xlsm> [--sem-salvar]

1. VBA atual (codigo_atual): mEQA.SincronizarMapaAnalitos / AvisoProvedorSemDados, gancho em Especificacoes e
   mLotesBlocos.SincronizarBlocos; senha das abas pelo marcador (senha_abas).
2. Roda SincronizarMapaAnalitos: cada analito do catalogo sem linha do provedor no mapa (EQA_Base W:Y) ganha
   "CAP|analito|analito" e "Controllab|analito|analito". Nada existente muda (conferido).
3. Painel M3 (rotulo acima da lista do provedor): "Controle externo (EQA)" ou, quando o provedor escolhido nao tem
   resultado para o analito, o aviso; ambar por formato condicional em M3:N4.
4. Fumaca: mapa antigo intacto; todo analito com CAP e Controllab no mapa; aviso vazio com o provedor que tem dado e
   preenchido com Controllab sem dado; reinstalar = 0 mudanca.
Encerra so o Excel que abriu. Nao imprime senha.
"""
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..', 'etapa1_multilote'))
import instalar_integracao as ii  # noqa: E402,F401  (antes do xlh)
import xlh  # noqa: E402
import codigo_atual  # noqa: E402
import senha_abas  # noqa: E402
from instalar_seguranca_usuarios import foto_protecao, devolver_protecao  # noqa: E402

MUDANCAS = []
ROTULO = 'Controle externo (EQA)'
F_M3 = ('=IF(AvisoProvedorSemDados($C$3,$M$4,EQA_Base!$A:$E)="","' + ROTULO + '",'
        '"Sem resultados de CEQ no "&$M$4&" para este analito")')
CF_M3 = '=AvisoProvedorSemDados($C$3,$M$4,EQA_Base!$A:$E)<>""'


def log(m):
    print(m, flush=True)


def mapa(wb):
    v = wb.Worksheets('EQA_Base').Range('W2:Y201').Value
    return [tuple('' if x is None else str(x) for x in r) for r in v]


def norm(f):
    return str(f or '').replace(' ', '').replace("'", '').upper()


def main(produto, caminho, salvar=True):
    try:
        sys.stdout.reconfigure(errors='replace')
    except Exception:                                  # noqa: BLE001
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
        log('1. VBA de todas as fontes')
        codigo_atual.instalar(ex, wb, produto, log)
        ex.xl.EnableEvents = False
        log('1b. modulos fora do codigo_atual (ex.: mBI) com a senha anterior escrita -> constante SENHA_ABAS')
        if senha_abas.SENHA_ANTIGA:
            lit = '"%s"' % senha_abas.SENHA_ANTIGA
            for c in wb.VBProject.VBComponents:
                cm = c.CodeModule
                k = 0
                for i in range(1, cm.CountOfLines + 1):
                    ln = cm.Lines(i, 1)
                    if lit in ln:
                        cm.ReplaceLine(i, ln.replace(lit, 'SENHA_ABAS'))
                        k += 1
                if k:
                    MUDANCAS.append(f'{c.Name}: {k} linha(s) com a senha anterior -> SENHA_ABAS')
        p = wb.Worksheets('Painel')
        espec = wb.Worksheets(str(ex.run(f"'{wb.Name}'!mLotes.AbaEspec")))
        antes = mapa(wb)

        log('2. mapa do CEQ = catalogo de analitos')
        n = int(ex.run(f"'{wb.Name}'!mEQA.SincronizarMapaAnalitos", teto=600) or 0)
        depois = mapa(wb)
        for i, (a, d) in enumerate(zip(antes, depois)):
            if any(a) and a != d:
                raise SystemExit(f'EQA_Base linha {i + 2} do mapa mudou ({a} -> {d}) -- nada foi salvo')
        if n:
            novos = [d for a, d in zip(antes, depois) if not any(a) and any(d)]
            MUDANCAS.append(f'mapa do CEQ: {n} linha(s) nova(s) ({", ".join(x[0] + " " + x[2] for x in novos[:12])}'
                            + (' ...' if len(novos) > 12 else '') + ')')
        log(f'   {n} linha(s) acrescentada(s)')

        log('3. Painel M3: aviso do provedor')
        area = str(p.Range('M3').MergeArea.Address)
        if area not in ('$M$3:$N$3', '$M$3'):
            raise SystemExit(f'Painel!M3 mesclada de outro jeito ({area}) -- nada foi salvo')
        m3 = str(p.Range('M3').Formula or '')
        if norm(m3) != norm(F_M3):
            if m3 not in ('', ROTULO):
                raise SystemExit(f'Painel!M3 ocupada: {m3!r} -- nada foi salvo')
            p.Range('M3').Formula = F_M3
            p.Range('M3').ShrinkToFit = True
            p.Range('M3').WrapText = False
            MUDANCAS.append('Painel M3: rotulo com o aviso do provedor')
        fcs = p.Range('M3').FormatConditions
        tem = False
        for k in range(1, fcs.Count + 1):
            try:
                if norm(fcs(k).Formula1).replace(';', ',') == norm(CF_M3):
                    tem = True
            except Exception:                          # noqa: BLE001
                pass
        if not tem:
            # Formula1 da formatacao condicional vai no idioma da interface (pt-BR: separador ';')
            try:
                fc = p.Range('M3:N4').FormatConditions.Add(2, 0, CF_M3.replace(',', ';'))     # xlExpression, pt-BR
            except Exception:                          # noqa: BLE001 -- interface em ingles
                fc = p.Range('M3:N4').FormatConditions.Add(2, 0, CF_M3)
            fc.Interior.Color = 0x9CEBFF                                 # ambar claro (BGR)
            fc.Font.Color = 0x00569C                                     # marrom-ambar
            fc.Font.Bold = True
            fc.StopIfTrue = False
            MUDANCAS.append('Painel M3:N4: ambar quando o provedor nao tem resultado')

        log('4. fumaca')
        ex.xl.Calculation = -4105
        ex.xl.CalculateFull()
        an = [str(espec.Cells(r, 1).Value).strip() for r in range(4, 44) if espec.Cells(r, 1).Value not in (None, '')]
        m = mapa(wb)
        ys = {(x[0].upper(), x[2].strip().upper()) for x in m if any(x)}
        falta = [(pv, a) for a in an for pv in ('CAP', 'CONTROLLAB') if (pv, a.upper()) not in ys]
        if falta:
            raise SystemExit(f'analito(s) sem linha no mapa depois da sincronizacao: {falta[:6]} -- nada foi salvo')
        base = wb.Worksheets('EQA_Base').Range('A2:E3000').Value
        com_cap = next((a for a in an if any(str(r[0] or '') == 'CAP' and str(r[4] or '').strip().upper() == a.upper()
                                             for r in base)), None)
        av = lambda a, pv: str(ex.run(f"'{wb.Name}'!mEQA.AvisoProvedorSemDados", a, pv) or '')  # noqa: E731
        if com_cap:
            if av(com_cap, 'CAP'):
                raise SystemExit(f'aviso com CAP em analito que tem resultado ({com_cap}) -- nada foi salvo')
            tem_ctl = any(str(r[0] or '') == 'Controllab' and str(r[4] or '').strip().upper() == com_cap.upper()
                          for r in base)
            if not tem_ctl and 'controle externo' not in av(com_cap, 'Controllab'):
                raise SystemExit('aviso vazio com Controllab sem resultado -- nada foi salvo')
        log(f'   {len(an)} analito(s) com CAP e Controllab no mapa; aviso conferido em {com_cap!r}')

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
        ex.fechar()


if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) < 2:
        raise SystemExit(__doc__)
    main(a[0], a[1], salvar='--sem-salvar' not in a)
