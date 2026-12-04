# -*- coding: utf-8 -*-
"""QA do ADR-107 (03/12/2026, entrega 52): CEQ digitado direto nas abas por qualquer usuario logado, Data do resultado
obrigatoria, EQA_Base sem teto de linhas e, na Hematologia, provedor por analito pelo Painel. Roda numa COPIA instalada;
nada e salvo.

Uso: python qa_adr107.py <Bioquimica|Hematologia> <copia_instalada.xlsm> <saida.json>

  D02 logado como TECNICO, nas duas abas: a ultima linha da tabela esta vazia; colunas de digitacao (A..N, Q, R, Data)
      destravadas e as de formula travadas; escrever numa coluna de formula e recusado (aba protegida)
  D01 TECNICO digita uma linha nova em cada aba (CAP e Controllab), celula por celula, com os eventos ligados: o Provedor
      vem sozinho, a tabela ganha outra linha vazia, as formulas (O = Bias %) vem junto e calculam, CEQ_ALTERADO na trilha
      e o Z3 avisa a edicao nao consolidada
  D03 Data obrigatoria: a janela (SalvarCEQ) recusa sem data, 31/02, ano com 2 digitos e data futura (ERRO|17, nada
      gravado); com data grava a data na coluna; linha digitada sem data entra na contagem do Z5 e sai quando a data e
      digitada
  D04 ConsolidarSePendente leva as linhas digitadas a EQA_Base (CAP e Controllab, com os valores digitados); a Estatistica
      inteira (G, T, AC, AD de todas as linhas) = oraculo independente (qa_rodadas_cv.Oraculo) sobre a base, com o
      provedor de cada analito
  D05 trocar o provedor de um analito no Painel M4 (Hema e Bio): coluna AR do analito muda, PROVEDOR_ALTERADO na trilha,
      G/T/AC/AD do analito = oraculo com o outro provedor e nenhum outro analito muda; voltar restaura tudo
  D07 Hematologia: coluna AR "Provedor EQA" preenchida em todos os analitos e nenhuma formula do vies por analito
      (Estatistica linha 14 em diante, Painel) usa o eqProvedor global
  D06 sem teto: 6.000 linhas a mais na aba do CAP (simulacao, Uso = NAO) -> todas na EQA_Base (carimbo e contagem), a
      Estatistica nao muda (Uso = NAO nao entra no vies)
  V01 frmCEQ igual a especificacao (campo Data); auditoria da janela sem corte nem sobreposicao
  R00 seguranca do teste: arquivo de entrada intacto
"""
import datetime as dt
import json
import os
import sys
import time
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
sys.path.insert(0, os.path.join(AQUI, '..'))
import instalar_integracao as ii  # noqa: E402
from qa_inativar_ux import criar_usuario, fazer_login, USUARIO_QA  # noqa: E402
from qa_rodadas_cv import Oraculo, ler_base, igual_valor, provedores_linha, ultima_linha, ci  # noqa: E402
import auditoria_janelas  # noqa: E402

SETA = '→'
TABS = {'CAP': ('EQA.CAP_Dados', 'tblEQA_CAP_Dados'), 'Controllab': ('EQA.Controllab_Dados', 'tblEQA_Controllab_Dados')}
CAB_DATA = 'Data do resultado'
DIGITACAO = list(range(1, 15)) + [17, 18]
METRICAS = (('G', 'ABS'), ('T', 'SIGNED'), ('AC', 'N'), ('AD', 'NRODADAS'))
ROD = 'QA-107 R1'


def txt(v):
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return '' if v is None else str(v).strip()


def executar(produto, caminho, saida):
    hash0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    bio = produto.startswith('Bio')

    def run(macro, *a, teto=900):
        return q.run(macro, *a, teto=teto)

    def xrun(macro, *a):
        return q.ex.xl.Run(f"'{q.wb.Name}'!{macro}", *a)

    try:
        xl = q.ex.xl
        al = q.ws('Audit_Log')

        def aud0():
            return al.Cells(al.Rows.Count, 1).End(-4162).Row

        def aud(r0):
            return [(txt(al.Cells(r, 7).Value), txt(al.Cells(r, 24).Value)) for r in range(r0 + 1, aud0() + 1)]

        def tabela(prov):
            aba, nome = TABS[prov]
            ws = q.ws(aba)
            return ws, ws.ListObjects(nome)

        def col_data(lo):
            for i in range(1, lo.ListColumns.Count + 1):
                if str(lo.ListColumns(i).Name) == CAB_DATA:
                    return i
            return 0

        def ultima(lo):
            return lo.DataBodyRange.Row + lo.ListRows.Count - 1

        def linha_vazia(ws, r, cd):
            return not any(txt(ws.Cells(r, j).Value) for j in DIGITACAO + [cd])

        def recalc():
            q.ex.esperar()
            xl.Calculate()
            q.ex.esperar()

        e = q.ws('Estatística')
        ult_e = ultima_linha(e)

        def estat():
            recalc()
            return [list(v) for v in e.Range(f'A14:AU{ult_e}').Value]

        def conf_oraculo(linhas, so_analito=None, prov_forcado=None):
            """G/T/AC/AD de cada linha da Estatistica = Oraculo(base) com o provedor do analito."""
            base = ler_base(q)
            orc = Oraculo(base)
            prov_de = provedores_linha(q, bio)
            ano_v = q.nome('eqAnoEP').Value
            rod_v = q.nome('eqRodada').Value
            dif, n = [], 0
            for i, v in enumerate(linhas):
                an = txt(v[0])
                if not an or (so_analito and an.upper() != so_analito.upper()):
                    continue
                pv = prov_forcado if (prov_forcado and so_analito) else prov_de(an)
                for c, met in METRICAS:
                    esp = orc.bias(an, ano_v, pv, rod_v, met)
                    n += 1
                    if not igual_valor(v[ci(c)], esp):
                        dif.append((14 + i, an, c, v[ci(c)], esp))
            return n, dif

        # ------------------------------------------------------------ login TECNICO
        criar_usuario(q, USUARIO_QA, 'TÉCNICO')
        papel = fazer_login(q, USUARIO_QA)
        papel_nome = txt(q.nome('currentUser').Value)
        hoje = dt.datetime.now()
        # data como serial: o datetime do pywin32 vai como UTC e chegava 03:00 (fuso -3) na trilha
        serial_hoje = float((dt.date(hoje.year, hoje.month, hoje.day) - dt.date(1899, 12, 30)).days)
        try:
            ano = int(float(q.nome('eqAnoEP').Value))
        except Exception:                                # noqa: BLE001
            ano = hoje.year

        # analito canonico de cada provedor (o primeiro do mapa que esta na Estatistica)
        nomes_est = {txt(v[0]).upper() for v in e.Range(f'A14:A{ult_e}').Value if txt(v[0])}
        escolha = {}
        for prov in TABS:
            mapa = xrun('mEQA.MapaDoProvedor', prov) or ()
            par = next(((str(m[0]), str(m[1])) for m in mapa if str(m[1]).strip().upper() in nomes_est), None)
            escolha[prov] = par

        # ------------------------------------------------------------ D02 travas e linha vazia
        res2, ok2 = {}, True
        for prov in TABS:
            ws, lo = tabela(prov)
            cd = col_data(lo)
            u = ultima(lo)
            trav = {j: bool(ws.Cells(u, j).Locked) for j in range(1, lo.ListColumns.Count + 1)}
            erradas = [j for j, t in trav.items() if t == (j in DIGITACAO or j == cd)]
            # A protecao e UserInterfaceOnly: a escrita por COM (como a de macro) passa, so a da tela e barrada. Por isso
            # nao se escreve no O: confere-se o que barra o tecnico na tela -- celula travada com a aba protegida e a
            # validacao do ADR-090 que recusa digitacao na coluna de formula.
            try:
                recusou = (bool(ws.Cells(u, 15).Locked) and ws.Cells(u, 15).HasFormula
                           and ws.Cells(u, 15).Validation.Type == 7 and bool(ws.Cells(u, 15).Validation.ShowError))
            except Exception:                                  # noqa: BLE001
                recusou = False
            okk = (cd == 25 and linha_vazia(ws, u, cd) and not erradas and recusou and bool(ws.ProtectContents))
            ok2 = ok2 and okk
            res2[prov] = {'coluna_data': cd, 'ultima': u, 'vazia': linha_vazia(ws, u, cd), 'travas_erradas': erradas,
                          'formula_recusada': recusou, 'protegida': bool(ws.ProtectContents)}
        reg('D02 TÉCNICO: última linha vazia; digitação (A..N, Q, R, Data) destravada e fórmulas travadas; escrever no '
            'Bias % é recusado', ok2,
            {'papel': papel or papel_nome, 'abas': res2})

        # ------------------------------------------------------------ D01 digitacao direta
        res1, ok1, novas = {}, True, {}
        xl.EnableEvents = True
        auto_exp = xl.AutoCorrect.AutoExpandListRange
        xl.AutoCorrect.AutoExpandListRange = True       # o caso de risco: Z4 encostado na tabela
        for prov in TABS:
            ws, lo = tabela(prov)
            cd = col_data(lo)
            nm = escolha[prov][0] if escolha[prov] else f'QA107 {prov}'
            ws.Activate()
            q.ex.esperar()
            n0 = lo.ListRows.Count
            r = ultima(lo)
            a0 = aud0()
            valores = [(2, ROD), (3, ano), (4, nm), (5, 'QA107-01'), (6, 110), (7, 100), (12, 'Acceptable'),
                       (cd, serial_hoje)]
            erro = None
            for c, v in valores:
                try:
                    ws.Cells(r, c).Select()
                    ws.Cells(r, c).Value = v
                    q.ex.esperar()
                except Exception as ex_:                       # noqa: BLE001
                    erro = f'{c}: {ex_!r}'
                    break
            recalc()
            bias = ws.Cells(r, 15).Value
            okk = (erro is None and txt(ws.Cells(r, 1).Value) == prov and lo.ListRows.Count == n0 + 1
                   and linha_vazia(ws, ultima(lo), cd) and ws.Cells(r, 15).HasFormula
                   and isinstance(bias, float) and abs(bias - 10.0) < 1e-9
                   and any(a == 'CEQ_ALTERADO' for a, _ in aud(a0))
                   and txt(ws.Range('Z3').Value).startswith('⚠ HÁ EDIÇÃO NÃO CONSOLIDADA')
                   and lo.ListColumns.Count == 25 and txt(ws.Range('Z1').Value) == 'ESTADO DA CONSOLIDAÇÃO')
            ok1 = ok1 and okk
            novas[prov] = (r, nm)
            res1[prov] = {'analito': nm, 'linha': r, 'erro': erro, 'provedor': txt(ws.Cells(r, 1).Value),
                          'linhas_antes': n0, 'linhas_depois': lo.ListRows.Count, 'bias': bias,
                          'trilha': [x for x in aud(a0) if x[0] == 'CEQ_ALTERADO'][-1:], 'Z3': txt(ws.Range('Z3').Value)[:60], 'colunas': lo.ListColumns.Count, 'Z1': txt(ws.Range('Z1').Value)}
        xl.EnableEvents = False
        xl.AutoCorrect.AutoExpandListRange = auto_exp
        reg('D01 TÉCNICO digita uma linha em cada aba (CAP e Controllab): Provedor sozinho, linha vazia nova, Bias % '
            'calculado (10,0), CEQ_ALTERADO e Z3 "edição não consolidada"', ok1, res1)

        # ------------------------------------------------------------ D03 data obrigatoria
        nm_cap = novas['CAP'][1]

        def campos(data, am):
            return ['CAP', ROD, str(ano), nm_cap, am, '120', '100', '', '', '', '', 'Acceptable', '', '', '',
                    'qa_adr107', data]
        futuro = (hoje + dt.timedelta(days=3)).strftime('%d/%m/%Y')
        rec = {k: str(xrun('mCEQForm.SalvarCEQ', campos(d, f'QA107-D{k}'))) for k, d in
               (('sem', ''), ('31fev', f'31/02/{hoje.year}'), ('aa', '15/03/26'), ('futuro', futuro))}
        ws_c, lo_c = tabela('CAP')
        cd_c = col_data(lo_c)
        ok_g = str(xrun('mCEQForm.SalvarCEQ', campos(hoje.strftime('%d/%m/%Y'), 'QA107-D5')))
        lin_g = int(ok_g.split('|')[1]) if ok_g.startswith('OK|') else 0
        dv = ws_c.Cells(lin_g, cd_c).Value if lin_g else None

        def z5():
            recalc()
            s = txt(ws_c.Range('Z5').Value)
            try:
                return int(s.split(' ')[0])
            except Exception:                              # noqa: BLE001
                return None
        z5_0 = z5()
        xl.EnableEvents = True
        ws_c.Activate()
        r_sd = ultima(lo_c)
        for c, v in ((2, ROD), (3, ano), (4, nm_cap), (5, 'QA107-SD'), (6, 105), (7, 100), (12, 'Acceptable')):
            ws_c.Cells(r_sd, c).Value = v
            q.ex.esperar()
        z5_1 = z5()
        ws_c.Cells(r_sd, cd_c).Value = serial_hoje
        q.ex.esperar()
        z5_2 = z5()
        xl.EnableEvents = False
        ok3 = (all(v.startswith('ERRO|17|') for v in rec.values()) and ok_g.startswith('OK|')
               and hasattr(dv, 'year') and (dv.year, dv.month, dv.day) == (hoje.year, hoje.month, hoje.day)
               and z5_0 is not None and z5_1 == z5_0 + 1 and z5_2 == z5_0)
        reg('D03 Data obrigatória: a janela recusa sem data, 31/02, ano com 2 dígitos e data futura (ERRO|17); com data '
            'grava a data; linha digitada sem data entra no Z5 e sai quando a data é digitada',
            ok3, {'recusas': rec, 'gravou': ok_g, 'data_gravada': str(dv), 'Z5': [z5_0, z5_1, z5_2]})

        # ------------------------------------------------------------ D08 formulas acumuladas (T52-1)
        # O ListRows.Add estendia as faixas acumuladas (COUNTIF($B$2:$B5) virava $B$2:$B6) e a rodada nova ficava sem
        # ordem_rodada (some do Resumo). Digita uma 2a amostra da mesma rodada em cada aba e confere: cada coluna calculada
        # com uma so formula R1C1, e a ordem_rodada (T) = oraculo calculado a partir da coluna B.
        res8, ok8 = {}, True
        xl.EnableEvents = True
        for prov in TABS:
            ws, lo = tabela(prov)
            cd = col_data(lo)
            nm = novas[prov][1]
            ws.Activate()
            q.ex.esperar()
            r = ultima(lo)
            erro = None
            for c, v in [(2, ROD), (3, ano), (4, nm), (5, 'QA107-02'), (6, 105), (7, 100), (12, 'Acceptable'),
                         (cd, serial_hoje)]:
                try:
                    ws.Cells(r, c).Select()
                    ws.Cells(r, c).Value = v
                    q.ex.esperar()
                except Exception as ex_:                       # noqa: BLE001
                    erro = f'{c}: {ex_!r}'
                    break
            recalc()
            corpo = lo.DataBodyRange
            dist = {}
            for j in range(1, lo.ListColumns.Count + 1):
                if j in DIGITACAO or j == cd:
                    continue
                v = corpo.Columns(j).FormulaR1C1
                fs = {str(x[0]) for x in v if str(x[0]).startswith('=')} if not isinstance(v, str) else {v}
                if len(fs) > 1:
                    dist[j] = sorted(fs)[:3]
            colb = [txt(x[0]) for x in corpo.Columns(2).Value]
            colt = [x[0] for x in corpo.Columns(20).Value]
            vistos, m, esp = set(), 0, []
            for b in colb:
                if not b:
                    esp.append('')
                elif b.upper() in vistos:          # COUNTIF nao diferencia maiusculas
                    esp.append('')
                else:
                    vistos.add(b.upper())
                    m += 1
                    esp.append(m)
            erradas = [(lo.DataBodyRange.Row + i, colb[i], colt[i], esp[i]) for i in range(len(colb))
                       if not ((esp[i] == '' and colt[i] in (None, '')) or
                               (esp[i] != '' and isinstance(colt[i], float) and int(colt[i]) == esp[i]))]
            okk = erro is None and not dist and not erradas
            ok8 = ok8 and okk
            res8[prov] = {'linha': r, 'erro': erro, 'formulas_distintas': dist, 'ordem_rodada_erradas': erradas[:6],
                          'ordem_rodada_da_rodada': [colt[i] for i in range(len(colb)) if colb[i] == ROD]}
        xl.EnableEvents = False
        reg('D08 Fórmulas acumuladas (T52-1): depois de digitar e gravar linhas novas, cada coluna calculada tem uma só '
            'fórmula e a ordem_rodada (T) = oráculo a partir da coluna B (a rodada nova aparece no Resumo)', ok8, res8)

        # ------------------------------------------------------------ D04 consolidacao + oraculo
        consol = run('mEQA.ConsolidarSePendente')
        q.run('mIncerteza.RecalcularIncerteza', teto=900)
        base = ler_base(q)
        chaves = {txt(r[20]).upper(): r for r in base if txt(r[20])}
        res4 = {}
        ok4b = True
        for prov, (r, nm) in novas.items():
            ch = f'{prov}|{ano}|{ROD}|{nm}|QA107-01'.upper()
            b = chaves.get(ch)
            okk = b is not None and txt(b[6]) == '110' and txt(b[7]) == '100' and txt(b[0]) == prov
            ok4b = ok4b and okk
            res4[prov] = {'chave': ch, 'na_base': b is not None, 'linha_base': [txt(x) for x in (b or [])[:8]]}
        linhas_e = estat()
        n4, dif4 = conf_oraculo(linhas_e)
        reg('D04 ConsolidarSePendente leva as linhas digitadas (CAP e Controllab) à EQA_Base; a Estatística inteira '
            '(G, T, AC, AD) = oráculo independente sobre a base, com o provedor de cada analito',
            consol is True and ok4b and n4 > 0 and not dif4,
            {'consolidou': consol, 'base': res4, 'conferidas': n4, 'diferencas': dif4[:10]})

        # ------------------------------------------------------------ D05 provedor pelo Painel M4
        p = q.ws('Painel')
        canon = escolha['CAP'][1] if escolha['CAP'] else None
        a5 = aud0()
        xl.EnableEvents = True
        p.Activate()
        q.ex.esperar()
        p.Range('C3').Value = canon
        q.ex.esperar()
        antes_p = txt(p.Range('M4').Value)
        outro = 'Controllab' if antes_p.upper() != 'CONTROLLAB' else 'CAP'
        erro5 = None
        try:
            p.Range('M4').Value = outro
            q.ex.esperar()
        except Exception as ex_:                               # noqa: BLE001
            erro5 = repr(ex_)
        xl.EnableEvents = False
        espec = q.espec()
        ar = {txt(a[0]).upper(): txt(b[0]) for a, b in zip(espec.Range('A4:A43').Value, espec.Range('AR4:AR43').Value)}
        l5 = estat()
        n5, dif5 = conf_oraculo(l5, so_analito=canon, prov_forcado=outro)
        outros_mudaram = [(14 + i, txt(v[0])) for i, (v, w) in enumerate(zip(linhas_e, l5))
                          if txt(v[0]).upper() != str(canon).upper() and any(not igual_valor(v[ci(c)], w[ci(c)])
                                                                              for c, _ in METRICAS)]
        tr5 = [d for a, d in aud(a5) if a == 'PROVEDOR_ALTERADO']
        m4_formula = str(p.Range('M4').Formula).startswith('=')
        xl.EnableEvents = True
        p.Range('M4').Value = antes_p
        q.ex.esperar()
        xl.EnableEvents = False
        l5b = estat()
        voltou = all(igual_valor(v[ci(c)], w[ci(c)]) for v, w in zip(linhas_e, l5b) for c, _ in METRICAS)
        # Hema (revisao 04/12): Delete na M4 nao grava provedor vazio na AR; a M4 volta a mostrar o provedor gravado
        del_ok, res_del = True, None
        if not bio:
            a5d = aud0()
            xl.EnableEvents = True
            p.Range('M4').MergeArea.ClearContents()
            q.ex.esperar()
            xl.EnableEvents = False
            recalc()
            ar_d = {txt(a[0]).upper(): txt(b[0]) for a, b in zip(espec.Range('A4:A43').Value, espec.Range('AR4:AR43').Value)}
            res_del = {'AR': ar_d.get(str(canon).upper()), 'M4': txt(p.Range('M4').Value),
                       'M4_formula': str(p.Range('M4').Formula)[:30],
                       'trilha': [d for a, d in aud(a5d) if a == 'PROVEDOR_ALTERADO']}
            del_ok = (res_del['AR'] == antes_p and res_del['M4'] == antes_p and res_del['M4_formula'].startswith('=')
                      and not res_del['trilha'])
        reg('D05 Painel M4 troca o provedor do analito: AR do analito muda, PROVEDOR_ALTERADO, G/T/AC/AD do analito = '
            'oráculo com o outro provedor, nenhum outro analito muda; voltar restaura a Estatística',
            canon is not None and erro5 is None and ar.get(str(canon).upper()) == outro and n5 > 0 and not dif5
            and not outros_mudaram and any(f'{antes_p} {SETA} {outro}' in d for d in tr5) and m4_formula and voltou
            and del_ok,
            {'analito': canon, 'antes': antes_p, 'outro': outro, 'erro': erro5, 'AR': ar.get(str(canon).upper()),
             'conferidas': n5, 'diferencas': dif5[:8], 'outros_mudaram': outros_mudaram[:8], 'trilha': tr5[-2:],
             'M4_volta_a_formula': m4_formula, 'voltou': voltou, 'delete_na_M4': res_del})

        # ------------------------------------------------------------ D07 Hematologia: AR e sem eqProvedor no vies
        if not bio:
            vazios = [txt(a[0]) for a, b in zip(espec.Range('A4:A43').Value, espec.Range('AR4:AR43').Value)
                      if txt(a[0]) and txt(b[0]) not in ('CAP', 'Controllab')]
            fs = e.Range(f'A14:BH{ult_e}').Formula
            com_global = [(14 + i, j) for i, lf in enumerate(fs) for j, f in enumerate(lf) if 'eqProvedor' in str(f)]
            fp = p.Range('A1:AZ200').Formula
            painel_global = [(i + 1, j + 1) for i, lf in enumerate(fp) for j, f in enumerate(lf) if 'eqProvedor' in str(f)]
            reg('D07 Hematologia: coluna AR "Provedor EQA" com o provedor de todos os analitos; nenhuma fórmula do viés por '
                'analito (Estatística 14+, Painel) usa o eqProvedor global',
                txt(espec.Range('AR3').Value) == 'Provedor EQA' and not vazios and not com_global and not painel_global,
                {'AR3': txt(espec.Range('AR3').Value), 'sem_provedor': vazios, 'estatistica_global': com_global[:6],
                 'painel_global': painel_global[:6]})

        # ------------------------------------------------------------ D06 sem teto
        N = 6000
        ws_c, lo_c = tabela('CAP')
        ws_c.Unprotect(ii.SENHA)
        r0 = ultima(lo_c)
        dados = [['CAP', 'QA107-SIM', ano, 'QA107 simulado', f'S{i:05d}', 1.0 + i % 7, 1.0, None, None, None, None,
                  'Acceptable', None, None, None, None, None, 'SIMULACAO qa_adr107'] for i in range(N)]
        t0 = time.time()
        ws_c.Range(ws_c.Cells(r0, 1), ws_c.Cells(r0 + N - 1, 18)).Value = dados
        lo_c.Resize(ws_c.Range(ws_c.Cells(1, 1), ws_c.Cells(r0 + N, lo_c.ListColumns.Count)))
        n_tab = int(xl.WorksheetFunction.CountA(lo_c.ListColumns(4).DataBodyRange))
        consol6 = run('mEQA.ConsolidarSePendente', teto=1800)
        dur = time.time() - t0
        base6 = ler_base(q)
        n_cap = sum(1 for r in base6 if txt(r[0]) == 'CAP')
        n_sim = sum(1 for r in base6 if txt(r[18]) == 'SIMULACAO qa_adr107')
        z1 = txt(q.ws('EQA_Base').Range('Z1').Value)
        ult_b = xrun('mEQA.UltimaLinhaBase')
        l6 = estat()
        igual6 = all(igual_valor(v[ci(c)], w[ci(c)]) for v, w in zip(linhas_e, l6) for c, _ in METRICAS)
        reg('D06 Sem teto: 6.000 linhas a mais no CAP (simulação) -> todas na EQA_Base (carimbo e contagem iguais à aba), '
            'a Estatística não muda (Uso = NAO)',
            consol6 is True and n_sim == N and n_cap == n_tab and f'CAP {n_tab} ' in z1 and len(base6) > 5000
            and int(ult_b) == len(base6) + 1 and igual6,
            {'linhas_aba_cap': n_tab, 'na_base_cap': n_cap, 'simuladas_na_base': n_sim, 'total_base': len(base6),
             'UltimaLinhaBase': ult_b, 'carimbo': z1[:160], 'segundos': round(dur, 1), 'estatistica_igual': igual6})

        # ------------------------------------------------------------ V01
        import instalar_frm_inativar as fi
        import ceq_form_spec as cq
        comp = q.wb.VBProject.VBComponents('frmCEQ')
        dif = fi._diferencas(comp, ii.codigo(cq.FONTE_CODIGO), cq.FORM, cq.CONTROLES)
        aj = auditoria_janelas.auditar('frmCEQ', cq.FORM, cq.CONTROLES)
        tem_data = any(c[1] == 'txtData' for c in cq.CONTROLES)
        reg('V01 frmCEQ igual à especificação, com o campo Data; auditoria da janela sem corte nem sobreposição',
            tem_data and not dif and not aj, {'diferencas': dif, 'auditoria': aj})
    except Exception as ex_:                           # noqa: BLE001
        reg('R99 Execução da suíte sem exceção', False, {'erro': repr(ex_), 'trace': traceback.format_exc()[-2000:]})
    finally:
        q.fechar(salvar=False)
    hash1 = sha256_arquivo(caminho)
    reg('R00 Segurança do teste: arquivo de entrada intacto (SHA-256 igual antes e depois; nada salvo nele)',
        hash0 == hash1, {'arquivo': caminho, 'sha256_antes': hash0, 'sha256_depois': hash1})
    if saida:
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [r for r in RES if r['resultado'] == 'FAIL']
    print(f'\n=== {produto} ADR-107 (CEQ digitado, data, sem teto, provedor por analito): '
          f'{len(RES) - len(falhas)} PASS / {len(falhas)} FAIL ===', flush=True)
    return falhas


if __name__ == '__main__':
    t0 = time.time()
    falhas = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    print(f'tempo {time.time() - t0:.0f}s')
    sys.exit(1 if falhas else 0)
