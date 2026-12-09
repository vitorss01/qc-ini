# -*- coding: utf-8 -*-
"""QA do ADR-105 (entrega 51): filtro unico, visto e editado no Painel e na Estatistica. COPIA instalada; nada e salvo.

Uso: python qa_adr105.py <Bioquimica|Hematologia> <copia_instalada.xlsm> [saida.json]

  T01 mudar o Painel para um periodo com dados do lote: a Estatistica acompanha sem outro clique (Hema: F4 sem aviso)
  T02 Tudo, ano, mes, so De, so Ate: n/Media/DP/CV (C:F) = oraculo proprio (tblCQ_Final) em todas as linhas
  T03 Painel B:E = Estatistica C:F por nivel (analito em tela)
  T04 INVARIANCIA: mudar o periodo nao muda vies, Sigma, classe, plano, CEQ, incerteza nem Eventos_Westgard
  T05 ET = 1,65*CV + |vies| e margem = ETp - ET com o CV do periodo
  T06 H3 vazio: a Estatistica e so do lote em uso, com o rotulo
  T07 os 5 campos editados na Estatistica PROTEGIDA: Painel igual, mesma aba em tela, espelhos intactos
  T08 entradas invalidas e varios campos de uma vez: filtro intacto
  T09 Ano com Periodo "Tudo" ou "Personalizado": vira "Ano inteiro" (pelas duas abas)
  T11 espelho sobrescrito com eventos desligados: C:F igual; reativar a aba devolve a formula
  T13 alerta ambar do Ate liga e desliga
  T14 tempo de uma mudanca de periodo (mediana de 10)
  T15 reaplicar o instalador nao muda nada      Y00 arquivo de entrada intacto
"""
import datetime as dt
import json
import math
import os
import statistics
import sys
import time
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..'))
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
from instalar_integracao import SENHA  # noqa: E402
import instalar_adr105 as i105  # noqa: E402
from instalar_seguranca_usuarios import foto_protecao, devolver_protecao  # noqa: E402

TUDO = 'Tudo (sem filtro)'
FIXAS = ['A', 'B', 'G', 'I', 'J', 'K', 'L', 'M', 'R', 'S', 'T', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AC', 'AD', 'AF', 'AG', 'AH',
         'AI', 'AJ', 'AK', 'AL', 'AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU']      # nao dependem do periodo


def dia(x):
    return x.replace(tzinfo=None).date() if hasattr(x, 'year') else None


def txt(x):
    if isinstance(x, float) and x == int(x):
        x = int(x)
    return '' if x is None else str(x).strip()


def ic(letras):
    n = 0
    for c in letras:
        n = n * 26 + ord(c) - 64
    return n - 1


def perto(a, b):
    if a in (None, '') or b in (None, ''):
        return a in (None, '', 0) and b in (None, '', 0)
    return isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))


def perto_dp(a, b, tol=1e-6):
    # DP/CV de valores iguais: o QC (soma de quadrados em float) da ruido ~1e-7 onde o oraculo da 0; invisivel (0,00)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= tol:
        return True
    return perto(a, b)


def executar(produto, caminho, saida):
    h0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    try:
        xl, bio = q.ex.xl, q.bio
        p, e = q.ws('Painel'), q.ws('Estatística')
        c = i105.CAMPOS[bio]
        fin = list(q.final_por_id().values())
        eq = txt(p.Range('L4').Value) if bio else txt(q.run('mEstatistica.EquipFiltro'))
        if bio and any(v not in (None, '') for ln in q.nome('Estat_Exclusoes').Value for v in ln):
            foto = foto_protecao(q.wb)
            e.Unprotect(SENHA)                                 # o oraculo nao repete a exclusao por datas da Bioquimica
            xl.EnableEvents = False
            for cel in e.Range('A8:M10').Cells:
                if not cel.Locked and not cel.HasFormula and cel.MergeArea.Cells(1, 1).Address == cel.Address:
                    cel.MergeArea.ClearContents()
            xl.Calculate()
            xl.EnableEvents = True
            devolver_protecao(q.wb, foto)                      # o T07 exige a aba protegida
            reg('P00 Exclusões da Bioquímica vazias na cópia', not any(
                v not in (None, '', 0) for ln in q.nome('Estat_Exclusoes').Value for v in ln), {})

        def estado():
            return {k: txt(p.Range(x).Value2) for k, x in
                    (('lote', 'H3'), ('ano', 'K3'), ('periodo', 'K4'), ('de', 'G3'), ('ate', 'G4'))}

        def painel(cel, v):
            """Como o usuario no Painel: eventos ligados, aba protegida."""
            if v is None:
                p.Range(cel).MergeArea.ClearContents()
            else:
                p.Range(cel).Value = v
            q.ex.esperar()

        def est(campo, v):
            e.Range(c[campo]).Value = v
            q.ex.esperar()

        def linhas():
            return [list(r) for r in e.Range(f'A14:AU{13 + 40 * q.nlv}').Value]

        def oraculo(an, nv, lote):
            de, ate = dia(p.Range('G3').Value), dia(p.Range('G4').Value)
            v = [float(r['RESULTADO']) for r in fin
                 if r['PARTICIPA_ESTATISTICA'] == 'SIM' and txt(r['ANALITO']) == an and int(r['NIVEL']) == nv
                 and txt(r['LOTE']) == lote and (not eq or txt(r['EQUIPAMENTO']).upper() == eq.upper())
                 and dia(r['DATA']) and (de is None or dia(r['DATA']) >= de) and (ate is None or dia(r['DATA']) <= ate)]
            n = len(v)
            m = math.fsum(v) / n if n else None
            d = math.sqrt(math.fsum((x - m) ** 2 for x in v) / (n - 1)) if n > 1 else None
            return n, m, d, (d / m * 100 if d is not None and m else None)

        def conferir():
            """C:F de todas as linhas contra o oraculo; devolve (divergencias, linhas com dado, total de n)."""
            lote, dif, com, tot = txt(e.Range(c['lote']).Value), [], 0, 0
            for k, r in enumerate(linhas()):
                if r[0] in (None, '', 0):
                    continue
                n, m, d, cv = oraculo(txt(r[0]), int(r[1]), lote)
                com, tot = com + (n > 0), tot + n
                if not (perto(r[2], n) and perto(r[3], m) and perto_dp(r[4], d) and perto_dp(r[5], cv, 1e-4)):
                    dif.append((14 + k, r[0], r[1], r[2:6], (n, m, d, cv)))
            return dif, com, tot

        # ------------------------------------------------ cenario: lote em uso, Tudo
        lote = txt(q.run('mLotes.LotePainel'))
        painel('H3', lote)
        dias = sorted({dia(r['DATA']) for r in fin if txt(r['LOTE']) == lote and r['PARTICIPA_ESTATISTICA'] == 'SIM'
                       and dia(r['DATA'])})
        d0, d1 = dias[0], dias[-1]
        serie = lambda d: dt.datetime(d.year, d.month, d.day)   # noqa: E731
        itens = [x.strip() for x in str(p.Range('K4').Validation.Formula1).replace(';', ',').split(',')]
        meses = [x for x in itens if len(x) == 3][:12]
        vazio_ano = d0.year - 1

        # T01: de um periodo sem o lote para um com ele
        painel('K4', TUDO)
        painel('G3', dt.datetime(vazio_ano, 1, 1))
        painel('G4', dt.datetime(vazio_ano, 12, 31))
        dif_v, com_v, _ = conferir()
        f4v = txt(e.Range('F4').Value)
        painel('K4', TUDO)
        dif_t, com_t, tot_t = conferir()
        f4t = txt(e.Range('F4').Value)
        okf = bio or (f4v.startswith('⚠ O lote') and f4t.startswith('Mesmo lote e período'))
        reg('T01 Sair de um período sem o lote: a Estatística acompanha o Painel sem outro clique',
            not dif_v and com_v == 0 and not dif_t and com_t > 0 and okf,
            {'lote': lote, 'dias': (str(d0), str(d1)), 'F4_vazio': f4v, 'F4_tudo': f4t, 'n_total': tot_t,
             'dif': (dif_v + dif_t)[:3]})

        # ------------------------------------------------ T02, T03, T05
        base = linhas()
        ev0 = q.ws('Eventos_Westgard').UsedRange.Value
        sig0 = q.nome('sigmaDoPlano').Value
        meio = dias[len(dias) // 2]
        cen = [('tudo', [('K4', TUDO)]),
               ('ano do lote', [('K3', d1.year), ('K4', 'Ano inteiro')]),
               ('mes', [('K4', meses[d1.month - 1])] if len(meses) == 12 else [('K4', itens[2])]),
               ('so De', [('K4', TUDO), ('G3', serie(meio))]),
               ('so Ate', [('K4', TUDO), ('G4', serie(meio))]),
               ('dois anos', [('K4', TUDO), ('G3', dt.datetime(vazio_ano, 7, 1)), ('G4', serie(d1))])]
        res, ok2, ok3, ok4, ok5, n_vistos, comp3 = {}, True, True, True, True, set(), 0
        sel = txt(q.nome('selAnalito').Value)
        for nome, acoes in cen:
            for cel, v in acoes:
                painel(cel, v)
            xl.Calculate()
            dif, com, tot = conferir()
            n_vistos.add(tot)
            lin = linhas()
            pb = [list(r) for r in p.Range(f'B7:E{6 + q.nlv}').Value]
            ec = [r[2:6] for r in lin if txt(r[0]) == sel][:q.nlv]
            # o Painel le no maximo 180 corridas do analito; com mais que isso o n dele e o da janela (por desenho)
            de, ate = dia(p.Range('G3').Value), dia(p.Range('G4').Value)
            runs = {txt(r['RUN']) for r in fin if txt(r['ANALITO']) == sel and txt(r['LOTE']) == lote
                    and r['PARTICIPA_ESTATISTICA'] == 'SIM' and (not eq or txt(r['EQUIPAMENTO']).upper() == eq.upper())
                    and dia(r['DATA']) and (de is None or dia(r['DATA']) >= de) and (ate is None or dia(r['DATA']) <= ate)}
            corte = len(runs) > 180
            comp3 += 0 if corte else sum(1 for b in ec if b[0])
            d3 = [] if corte else [(a, b) for a, b in zip(pb, ec) if not all(perto(x, y) for x, y in zip(a, b))]
            d4 = [(14 + k, col, a[ic(col)], b[ic(col)]) for k, (a, b) in enumerate(zip(base, lin)) for col in FIXAS
                  if a[ic(col)] != b[ic(col)] and not perto(a[ic(col)], b[ic(col)])]
            d5 = []
            for k, r in enumerate(lin):
                if isinstance(r[5], float) and isinstance(r[6], (int, float)):
                    if not perto(r[7], 1.65 * r[5] + abs(r[6])):
                        d5.append((14 + k, 'ET', r[7]))
                    elif isinstance(r[10], (int, float)) and not perto(r[13], r[10] - r[7]):
                        d5.append((14 + k, 'margem', r[13]))
            ok2, ok3, ok4, ok5 = ok2 and not dif, ok3 and not d3, ok4 and not d4, ok5 and not d5
            res[nome] = {'estado': estado(), 'linhas_com_dado': com, 'n_total': tot, 'T02': dif[:2], 'T03': d3[:2],
                         'T04': d4[:3], 'T05': d5[:2]}
        reg('T02 Tudo, ano, mês, só De, só Até e dois anos: n, Média, DP e CV = oráculo em todas as linhas',
            ok2 and len(n_vistos) >= 3, {'n_distintos': sorted(n_vistos), **res})
        reg('T03 Painel B:E = Estatística C:F do analito em tela, por nível', ok3 and comp3 > 0,
            {'analito': sel, 'niveis_comparados': comp3})
        painel('K4', TUDO)
        xl.Calculate()
        reg('T04 O período não muda viés, Sigma, classe, plano de CQ, CEQ, incerteza nem os eventos de Westgard',
            ok4 and (q.nome('sigmaDoPlano').Value == sig0 or perto(q.nome('sigmaDoPlano').Value, sig0)) and q.ws('Eventos_Westgard').UsedRange.Value == ev0,
            {'sigmaDoPlano': sig0})
        reg('T05 ET = 1,65·CV + |viés| e margem = ETp − ET, com o CV do período', ok5, {})

        # ------------------------------------------------ T06
        ativo = txt(q.nome('loteAtivo').Value)
        painel('H3', None)
        xl.Calculate()
        dif, com, _ = conferir()
        rot = txt(e.Range('I4' if bio else 'C4').Value)
        reg('T06 H3 vazio (TODOS): a Estatística mostra só o lote em uso, com o rótulo',
            not dif and com > 0 and txt(e.Range(c['lote']).Value) == ativo and 'só o lote em uso' in rot,
            {'lote': txt(e.Range(c['lote']).Value), 'ativo': ativo, 'rotulo': rot, 'dif': dif[:2]})
        painel('H3', lote)

        # ------------------------------------------------ T07: editar na Estatistica
        e.Activate()
        esp0 = {k: str(e.Range(x).Formula) for k, x in c.items()}
        lista_l = q.nome('lstLotes')
        lotes = [txt(v[0]) for v in lista_l.Value] if lista_l.Count > 1 else [txt(lista_l.Value)]
        outro = next((x for x in lotes if x and x != lote and any(txt(r['LOTE']) == x for r in fin)), None)
        passos, ok7 = {}, bool(e.ProtectContents) and all(v.startswith('=') for v in esp0.values())
        for rotulo, campo, v, esperado in (
                ('Período = Tudo', 'periodo', TUDO, {'periodo': TUDO, 'de': '', 'ate': ''}),
                ('Ano', 'ano', d1.year, {'ano': str(d1.year), 'periodo': 'Ano inteiro'}),
                ('Período = Tudo (2)', 'periodo', TUDO, {'periodo': TUDO, 'de': '', 'ate': ''}),
                ('De', 'de', serie(d0), {'de': str((d0 - dt.date(1899, 12, 30)).days)}),
                ('Até', 'ate', serie(d1), {'ate': str((d1 - dt.date(1899, 12, 30)).days)}),
                ('Lote', 'lote', outro, {'lote': outro}),
                ('Lote de volta', 'lote', lote, {'lote': lote})):
            if v is None:
                continue
            est(campo, v)
            s = estado()
            dif, _, tot = conferir()
            esp = {k: str(e.Range(x).Formula) for k, x in c.items()} == esp0
            bom = (all(s[k] == x for k, x in esperado.items()) and not dif and esp
                   and xl.ActiveSheet.Name == 'Estatística' and bool(e.ProtectContents) and bool(xl.EnableEvents))
            passos[rotulo] = {'ok': bom, 'estado': s, 'espelhos': esp, 'aba': xl.ActiveSheet.Name, 'n': tot, 'dif': dif[:2]}
            ok7 = ok7 and bom
        reg('T07 Ano, Período, Lote, De e Até editados na Estatística protegida: o Painel muda igual, a aba em tela é a '
            'mesma e os espelhos ficam intactos', ok7 and (outro is not None or len(lotes) < 2), passos)

        # ------------------------------------------------ T08
        est('periodo', TUDO)
        s0 = estado()
        ruins = {}
        for campo, v in (('lote', 'NAO-EXISTE-105'), ('lote', None), ('ano', 'abc'), ('ano', 12), ('periodo', 'Qualquer coisa'),
                         ('de', 'texto'), ('de', 5)):
            if v is None:
                e.Range(c[campo]).ClearContents()
                q.ex.esperar()
            else:
                est(campo, v)
            if estado() != s0 or {k: str(e.Range(x).Formula) for k, x in c.items()} != esp0:
                ruins[f'{campo}={v}'] = estado()
        est('de', serie(d1))
        s1 = estado()
        est('ate', serie(d1 - dt.timedelta(days=1)))                                 # De > Ate
        if estado() != s1:
            ruins['De > Ate'] = estado()
        est('periodo', TUDO)
        xl.Union(e.Range(c['de']), e.Range(c['ate'])).ClearContents()                            # varios campos
        q.ex.esperar()
        if estado() != s0 or {k: str(e.Range(x).Formula) for k, x in c.items()} != esp0:
            ruins['varios'] = estado()
        reg('T08 Entradas inválidas, lote apagado e vários campos de uma vez: filtro e espelhos intactos', not ruins, ruins)

        # ------------------------------------------------ T09
        r9 = {}
        for rotulo, prep, acao in (
                ('Estatística, de Tudo', lambda: painel('K4', TUDO), lambda: est('ano', d1.year)),
                ('Estatística, de Personalizado', lambda: painel('G3', serie(meio)), lambda: est('ano', d1.year)),
                ('Painel, de Tudo', lambda: painel('K4', TUDO), lambda: painel('K3', d1.year)),
                ('Painel, de Personalizado', lambda: painel('G3', serie(meio)), lambda: painel('K3', d1.year))):
            prep()
            acao()
            r9[rotulo] = (txt(p.Range('K4').Value), str(dia(p.Range('G3').Value)), str(dia(p.Range('G4').Value)))
        reg('T09 Escolher o Ano com "Tudo" ou "Personalizado" aplica o ano inteiro, nas duas abas',
            all(v == ('Ano inteiro', f'{d1.year}-01-01', f'{d1.year}-12-31') for v in r9.values()), r9)

        # ------------------------------------------------ T11
        painel('K4', TUDO)
        cf0 = [r[2:6] for r in linhas()]
        xl.EnableEvents = False
        e.Range(c['de']).Value = dt.datetime(2001, 1, 1)
        e.Range(c['ate']).Value = dt.datetime(2001, 1, 2)
        e.Unprotect(SENHA)
        e.Range(c['lote']).NumberFormat = '@'                  # como uma colagem vinda da Configuracao
        e.Range(c['lote']).Value = 'OUTRO-LOTE'
        xl.Calculate()
        cf1 = [r[2:6] for r in linhas()]
        xl.EnableEvents = True
        p.Activate()
        e.Activate()
        q.ex.esperar()
        esp = ({k: str(e.Range(x).Formula) for k, x in c.items()} == esp0 and all(e.Range(x).HasFormula for x in c.values())
               and txt(e.Range(c['lote']).Value) == lote)
        reg('T11 Espelho sobrescrito com eventos desligados: números iguais; reativar a aba devolve a fórmula',
            cf0 == cf1 and esp and estado()['de'] == '', {'cf_iguais': cf0 == cf1, 'espelhos': esp})

        # ------------------------------------------------ T13
        def cor(ws, cel):
            return int(ws.Range(cel).DisplayFormat.Interior.Color)
        p.Activate()
        dl = max(dia(r['DATA']) for r in fin if txt(r['LOTE']) == lote and r['PARTICIPA_ESTATISTICA'] == 'SIM'
                 and dia(r['DATA']) and (not bio or txt(r['EQUIPAMENTO']).upper() == eq.upper()))
        desl = (cor(p, 'G4'), cor(e, c['ate']))
        painel('G4', serie(dl))                                # nada escondido: nao acende
        xl.Calculate()
        desl2 = (cor(p, 'G4'), cor(e, c['ate']))
        painel('G4', serie(dl - dt.timedelta(days=1)))
        xl.Calculate()
        lig = (cor(p, 'G4'), cor(e, c['ate']))
        painel('K4', TUDO)
        xl.Calculate()
        vol = (cor(p, 'G4'), cor(e, c['ate']))
        reg('T13 Alerta âmbar no Até liga quando ele esconde resultado do lote; com o Até no último resultado ou Tudo, apagado',
            lig == (i105.AMBAR[0],) * 2 and desl == vol and i105.AMBAR[0] not in desl + desl2,
            {'ultimo': str(dl), 'no_ultimo': desl2, 'desl': desl, 'lig': lig, 'volta': vol})

        # ------------------------------------------------ T14
        ts = []
        for k in range(10):
            t = time.perf_counter()
            p.Range('K4').Value = 'Ano inteiro' if k % 2 == 0 else TUDO
            ts.append(time.perf_counter() - t)
        med = statistics.median(ts)
        reg('T14 Tempo de uma mudança de período no Painel (mediana de 10): até 1 s', med <= 1.0,
            {'mediana_s': round(med, 3), 'max_s': round(max(ts), 3)})

        # ------------------------------------------------ T15
        for w in (p, e):
            w.Unprotect(SENHA)
        xl.EnableEvents = False
        i105.MUDANCAS.clear()
        (i105.bio if bio else i105.hema)(q.wb, e)
        i105.tecnicas(q.wb, e, bio)
        i105.campos(q.ex, q.wb, e, bio)
        i105.alerta(q.wb, e, bio)
        reg('T15 Reaplicar o instalador não muda nada (idempotente)', not i105.MUDANCAS, {'mudancas': i105.MUDANCAS[:5]})
    except Exception as erro:                              # noqa: BLE001
        reg('Z99 Execucao sem excecao', False, {'erro': repr(erro), 'trace': traceback.format_exc()[-1500:]})
    finally:
        q.fechar(salvar=False)
    h1 = sha256_arquivo(caminho)
    reg('Y00 Arquivo de entrada intacto (SHA-256)', h0 == h1, {'antes': h0[:16], 'depois': h1[:16]})
    if saida:
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [r for r in RES if r['resultado'] == 'FAIL']
    print(f'\n=== {produto} ADR-105 (filtro único Painel = Estatística): {len(RES) - len(falhas)} PASS / '
          f'{len(falhas)} FAIL ===', flush=True)
    return falhas


if __name__ == '__main__':
    f = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if f else 0)
