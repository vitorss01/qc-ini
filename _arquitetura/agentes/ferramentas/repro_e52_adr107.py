# -*- coding: utf-8 -*-
"""Tester/QA, modo VALIDAR, entrega 52 (ADR-107). Script proprio, independente do qa_adr107.

Uso: python repro_e52_adr107.py <Bioquimica|Hematologia> <copia.xlsm> <saida.json>

Roda numa COPIA da producao (nunca salva). Como o tecnico faz: login TECNICO, digita 1 linha no CAP e 1 no Controllab
celula a celula com os eventos ligados (Data por ultimo), consolida pelo botao Consolidar (mEQA.AtualizarEQABase), troca o
provedor do analito no Painel M4 e confere o vies contra um ORACULO PROPRIO calculado a partir das abas de digitacao
(nao le a EQA_Base nem usa o qa_rodadas_cv.Oraculo). Oraculo: modo Ano EP explicito + Rodada TODAS (o da producao):
  amostra entra se o canonico (mapa W:Y) = analito, ano = Ano EP, Arquivo Fonte sem "SIMULA", avaliacao padronizada
  <> NAO AVALIADO, resultado e alvo numericos <> 0, chave provedor|ano|rodada|analito|amostra uma vez;
  bias = (resultado - alvo)/alvo*100; ABS = media por rodada de |bias|, depois media das rodadas; SIGNED idem com sinal;
  N = amostras; NRODADAS = rodadas. Provedor = o da ABA (nao a coluna A).
ET (H) = 1,65*CV + |vies|. Sigma (L) = max(0, (ETp - |vies|)/CVp), com CVp deduzido do estado anterior (mesmo CVp).
Dados de teste marcados "TESTE-AUDITORIA tester52" (Arquivo Fonte) e rodadas "TQA52 ...".
"""
import datetime as dt
import json
import os
import sys
import time
import traceback

RAIZ = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..'))
TESTES = os.path.join(RAIZ, '_arquitetura', 'integracao_dbseac', 'testes')
sys.path.insert(0, os.path.join(RAIZ, '_arquitetura', 'integracao_dbseac'))
sys.path.insert(0, TESTES)
import instalar_integracao  # noqa: E402,F401  (antes do xlh)
from qa_final import QA  # noqa: E402
from qa_inativar_ux import criar_usuario, fazer_login, USUARIO_QA  # noqa: E402

RES = []
MARCA = 'TESTE-AUDITORIA tester52'
ACEITO = {'ACCEPTABLE', 'ACEITAVEL', 'ACEITÁVEL', 'ACEITO', 'SATISFATORIO', 'SATISFATÓRIO', 'CONFORME', 'OK', 'APROVADO'}
NAO_ACEITO = {'UNACCEPTABLE', 'NAO ACEITAVEL', 'NÃO ACEITÁVEL', 'NAO ACEITO', 'NÃO ACEITO', 'INSATISFATORIO',
              'INSATISFATÓRIO', 'NAO CONFORME', 'NÃO CONFORME', 'DESVIO', 'REPROVADO'}
ABAS = {'CAP': ('EQA.CAP_Dados', 'tblEQA_CAP_Dados'), 'Controllab': ('EQA.Controllab_Dados', 'tblEQA_Controllab_Dados')}


def reg(tid, desc, ok, evid):
    st = 'PASS' if ok is True else ('NAO_EXECUTADO' if ok is None else 'FAIL')
    RES.append({'id': tid, 'teste': desc, 'resultado': st, 'evidencia': evid})
    print(f'{st} {tid} {desc} -- ' + json.dumps(evid, ensure_ascii=False, default=str)[:700], flush=True)


def t(v):
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return '' if v is None else str(v).strip()


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def igual(a, b, tol=1e-9):
    if num(a) and num(b):
        return abs(a - b) <= tol * max(1.0, abs(a), abs(b))
    return t(a) == t(b)


def status(av):
    s = t(av).upper()
    if s in ACEITO:
        return 'ACEITO'
    if s in NAO_ACEITO:
        return 'NAO ACEITO'
    return 'NAO AVALIADO'


def oraculo(linhas_abas, mapa, analito, ano, prov):
    """linhas_abas[prov] = lista de linhas A..R (18) da aba do provedor."""
    vistos, rod = set(), {}
    for r in linhas_abas[prov]:
        nome = t(r[3])
        if not nome:
            continue
        if mapa.get((prov.upper(), nome.upper()), '').upper() != analito.upper():
            continue
        try:
            if int(float(t(r[2]))) != int(ano):
                continue
        except ValueError:
            continue
        if 'SIMULA' in t(r[17]).upper():
            continue
        if status(r[11]) == 'NAO AVALIADO':
            continue
        x, a = r[5], r[6]
        if not (num(x) and num(a)) or x == 0 or a == 0:
            continue
        ch = f'{prov}|{t(r[2])}|{t(r[1])}|{nome}|{t(r[4])}'.upper()
        if ch in vistos:
            continue
        vistos.add(ch)
        b = (x - a) / a * 100
        k = f'{int(float(t(r[2])))}|{t(r[1]).upper()}'
        rod.setdefault(k, []).append(b)
    if not rod:
        return {'G': 'SEM EP', 'T': 'SEM EP', 'AC': 'SEM EP', 'AD': 'SEM EP'}
    g = sum(sum(abs(b) for b in v) / len(v) for v in rod.values()) / len(rod)
    s = sum(sum(v) / len(v) for v in rod.values()) / len(rod)
    return {'G': g, 'T': s, 'AC': float(sum(len(v) for v in rod.values())), 'AD': float(len(rod))}


def executar(produto, copia, saida):
    q = QA(produto, copia)
    xl = q.ex.xl
    bio = produto.startswith('Bio')
    try:
        def esperar():
            q.ex.esperar()

        def recalc():
            esperar()
            xl.Calculate()
            esperar()

        al = q.ws('Audit_Log')

        def audit_tail(n0):
            u = al.UsedRange.Row + al.UsedRange.Rows.Count - 1
            if u <= n0:
                return u, []
            v = al.Range(al.Cells(n0 + 1, 1), al.Cells(u, al.UsedRange.Column + al.UsedRange.Columns.Count - 1)).Value
            return u, [' | '.join(t(x) for x in row if t(x)) for row in v]

        def audit_n():
            return al.UsedRange.Row + al.UsedRange.Rows.Count - 1

        criar_usuario(q, USUARIO_QA, 'TÉCNICO')
        papel = fazer_login(q, USUARIO_QA)
        ano = q.nome('eqAnoEP').Value
        rodsel = t(q.nome('eqRodada').Value).upper()
        if not num(ano) or rodsel not in ('TODAS', 'TODOS', ''):
            reg('P00', 'pré-condição do oráculo (Ano EP explícito, Rodada TODAS)', None, {'ano': ano, 'rodada': rodsel})
            return
        ano = int(ano)
        eb = q.ws('EQA_Base')
        mapa = {}
        for r in eb.Range('W2:Y201').Value:
            if t(r[1]) and t(r[2]):
                mapa[(t(r[0]).upper(), t(r[1]).upper())] = t(r[2])
        e = q.ws('Estatística')
        ult = 14
        while t(e.Cells(ult + 1, 1).Value):
            ult += 1
        rng = f'A14:AU{ult}'
        ci = {c: i for i, c in enumerate(
            ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V',
             'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD'])}

        def est():
            recalc()
            return [list(r) for r in e.Range(rng).Value]

        analitos = []
        for r in e.Range(f'A14:A{ult}').Value:
            if t(r[0]) and t(r[0]) not in analitos:
                analitos.append(t(r[0]))

        def nome_prov(prov, an):
            return next((nm for (p, nm), c in mapa.items() if p == prov.upper() and c.upper() == an.upper()), None)

        p = q.ws('Painel')
        atual = t(p.Range('C3').Value)
        cand = [atual] + [a for a in analitos if a != atual]
        A = next((a for a in cand if a in analitos and nome_prov('CAP', a) and nome_prov('Controllab', a)), None)
        mapa_criado = None
        if A is None:
            # nenhum analito tem nome Controllab no mapa (W:Y da EQA_Base, editavel): o teste cria um, como o ADM faria
            A = next((a for a in cand if a in analitos and nome_prov('CAP', a)), None)
            if A is None:
                reg('P00', 'analito com mapa do CAP', None, {'mapa_n': len(mapa)})
                return
            w = eb.Range('W2:Y201').Value
            i = next(i for i, r in enumerate(w) if not t(r[0]) and not t(r[1]) and not t(r[2]))
            eb.Range(f'W{2 + i}:Y{2 + i}').Value = (('Controllab', f'TQA52 {A}', A),)
            mapa[('CONTROLLAB', f'TQA52 {A}'.upper())] = A
            mapa_criado = f'W{2 + i}:Y{2 + i} = Controllab | TQA52 {A} | {A}'
        nomes = {pv: [nm for (pp, nm), c in mapa.items() if pp == pv.upper() and c.upper() == A.upper()] for pv in ABAS}
        # o nome original (com maiusculas) vem do mapa da aba W:Y
        orig = {}
        for r in eb.Range('W2:Y201').Value:
            if t(r[2]).upper() == A.upper() and t(r[0]).upper() in ('CAP', 'CONTROLLAB') and t(r[0]) not in orig:
                orig[t(r[0])] = t(r[1])
        orig = {('CAP' if k.upper() == 'CAP' else 'Controllab'): v for k, v in orig.items()}
        xl.EnableEvents = True
        if atual != A:
            p.Activate()
            esperar()
            p.Range('C3').Value = A
            esperar()
        reg('P01', 'preparação: login TÉCNICO, Ano EP/Rodada, analito com mapa nos dois provedores', True,
            {'mapa_criado_pelo_teste': mapa_criado, 'papel': papel, 'ano_ep': ano, 'rodada': rodsel, 'analito': A, 'nome_CAP': orig.get('CAP'),
             'nome_Controllab': orig.get('Controllab'), 'painel_C3': t(p.Range('C3').Value),
             'M4': t(p.Range('M4').Value), 'eqProvedor': t(q.nome('eqProvedor').Value)})
        E0 = est()

        # ------------------------------------------------------------ digitacao direta
        hoje = dt.date.today()
        serial = float((hoje - dt.date(1899, 12, 30)).days)
        futuro = serial + 5.0
        lin = {}
        plano = [('CAP', 'TQA52 R1', 'TQA52-01', 104.0, 100.0, 'Acceptable'),
                 ('Controllab', 'TQA52 C1', 'TQA52-02', 97.0, 100.0, 'Satisfatório'),
                 ('Controllab', 'TQA52 C1', 'TQA52-03', 92.0, 100.0, 'Insatisfatório')]
        for prov, rot, am, x, a, av in plano:
            aba, tab = ABAS[prov]
            ws = q.ws(aba)
            lo = ws.ListObjects(tab)
            ws.Activate()
            esperar()
            n0 = lo.ListRows.Count
            r = lo.DataBodyRange.Row + n0 - 1
            prot = bool(ws.ProtectContents)
            # pre: ultima linha vazia, digitacao destravada, formulas travadas
            trav0 = {c: bool(ws.Cells(r, c).Locked) for c in (1, 4, 6, 12, 15, 16, 19, 23, 25)}
            a0 = audit_n()
            z5_0 = t(ws.Range('Z5').Value)
            erro = None
            try:
                for c, v in ((2, rot), (3, float(ano)), (4, orig[prov]), (5, am), (6, x), (7, a), (12, av),
                             (18, MARCA)):
                    ws.Cells(r, c).Value = v
                    esperar()
            except Exception as ex_:  # noqa: BLE001
                erro = repr(ex_)
            recalc()
            # realce da linha sem data (DisplayFormat), antes da data
            r_novo = lo.DataBodyRange.Row + lo.ListRows.Count - 1
            cor_sem = ws.Cells(r, 25).DisplayFormat.Interior.Color
            cor_vazia = ws.Cells(r_novo, 25).DisplayFormat.Interior.Color
            cor_acima = ws.Cells(r - 1, 25).DisplayFormat.Interior.Color
            tem_d_acima = bool(t(ws.Cells(r - 1, 4).Value)) and not t(ws.Cells(r - 1, 25).Value)
            z5_sem = t(ws.Range('Z5').Value)
            z3_sem = t(ws.Range('Z3').Value)
            # data futura: a validacao da celula recusa (Validation.Value), depois a data de hoje
            ws.Cells(r, 25).Value = futuro
            esperar()
            val_fut = bool(ws.Cells(r, 25).Validation.Value)
            ws.Cells(r, 25).Value = serial
            esperar()
            val_hoje = bool(ws.Cells(r, 25).Validation.Value)
            recalc()
            cor_com = ws.Cells(r, 25).DisplayFormat.Interior.Color
            z5_com = t(ws.Range('Z5').Value)
            _, tr = audit_tail(a0)
            bias_cel = ws.Cells(r, 15).Value
            fs = {c: t(ws.Cells(r, c).Formula) for c in (15, 16, 19, 20, 21, 22, 23, 24)}
            fs_novo = {c: t(ws.Cells(r_novo, c).Formula) for c in (15, 16, 19, 20, 23)}
            fs_ant = {c: t(ws.Cells(r - 1, c).Formula) for c in (19, 20)}
            trav_r = {c: bool(ws.Cells(r, c).Locked) for c in (1, 4, 6, 12, 15, 16, 19, 23, 25)}
            trav_n = {c: bool(ws.Cells(r_novo, c).Locked) for c in (1, 4, 6, 12, 15, 16, 19, 23, 25)}
            dv_n = None
            try:
                dv_n = (ws.Cells(r_novo, 25).Validation.Type, t(ws.Cells(r_novo, 25).Validation.Formula2))
            except Exception as ex_:  # noqa: BLE001
                dv_n = repr(ex_)
            lin[(prov, am)] = r
            tv = {c: t(ws.Cells(rr, c).Value) for rr in (r - 1, r) for c in (19, 20)}
            ok_trav = (all(not trav_n[c] for c in (1, 4, 6, 12, 25)) and all(trav_n[c] for c in (15, 16, 19, 23))
                       and all(not trav_r[c] for c in (1, 4, 6, 12, 25)) and all(trav_r[c] for c in (15, 16, 19, 23)))
            ok = (erro is None and t(ws.Cells(r, 1).Value) == prov and lo.ListRows.Count == n0 + 1
                  and r_novo == r + 1 and not t(ws.Cells(r_novo, 4).Value)
                  and num(bias_cel) and igual(bias_cel, (x - a) / a * 100)
                  and fs[15].startswith('=') and f'F{r}' in fs[15] and fs_novo[15].startswith('=') and f'F{r_novo}' in fs_novo[15]
                  and ok_trav and prot and any('CEQ_ALTERADO' in s for s in tr) and z3_sem.startswith('⚠')
                  and lo.ListColumns.Count == 25 and t(ws.Range('Z1').Value) == 'ESTADO DA CONSOLIDAÇÃO')
            reg(f'D1-{prov}-{am}', f'digitação direta no {aba} (TÉCNICO): Provedor sozinho, tabela cresce, fórmula do Bias% '
                'na linha certa, travas, CEQ_ALTERADO, Z3 avisa', ok,
                {'linha': r, 'erro': erro, 'provedor_col_A': t(ws.Cells(r, 1).Value), 'linhas': [n0, lo.ListRows.Count],
                 'nova_vazia': r_novo, 'bias_celula': bias_cel, 'bias_calc': (x - a) / a * 100, 'O_formula': fs[15],
                 'O_nova': fs_novo[15], 'travas_pre_ultima': trav0, 'travas_linha': trav_r, 'travas_nova': trav_n,
                 'protegida': prot, 'trilha': [s[:120] for s in tr if 'CEQ_ALTERADO' in s][-1:], 'Z3': z3_sem[:90],
                 'colunas': lo.ListColumns.Count})
            # a tabela tem linhas em faixas (cor alternada): o realce e a cor do formato condicional, que some com a data
            ok_d = (cor_sem != cor_vazia and cor_com != cor_sem and ((cor_acima == cor_sem) == tem_d_acima)
                    and val_fut is False and val_hoje is True and dv_n and isinstance(dv_n, tuple) and dv_n[0] == 4
                    and abs(ws.Cells(r, 25).Value2 - serial) < 1e-9 and t(ws.Cells(r, 25).Text) == hoje.strftime('%d/%m/%Y'))
            reg(f'D3-{prov}-{am}', 'Data: linha sem data realçada NA LINHA CERTA (DisplayFormat), some com a data; validação '
                'recusa data futura e aceita hoje; linha nova com validação de data; texto dd/mm/aaaa', ok_d,
                {'cor_sem_data': cor_sem, 'cor_linha_vazia': cor_vazia, 'cor_linha_acima': cor_acima,
                 'acima_tem_analito_sem_data': tem_d_acima, 'cor_com_data': cor_com, 'valida_futura': val_fut,
                 'valida_hoje': val_hoje, 'dv_linha_nova': dv_n, 'texto': t(ws.Cells(r, 25).Text),
                 'Z5_antes/sem/com': [z5_0, z5_sem, z5_com]})
            # contagem de "sem data" no Z5: +1 sem a data e volta com a data
            try:
                n_ = [int(s.split(' ')[0]) for s in (z5_0, z5_sem, z5_com)]
                okz = n_[1] == n_[0] + 1 and n_[2] == n_[0]
            except Exception:  # noqa: BLE001
                okz = False
            reg(f'D3z-{prov}-{am}', 'Z5 conta a linha sem data (+1) e volta ao valor com a data', okz,
                {'Z5': [z5_0, z5_sem, z5_com]})
            reg(f'F1-{prov}-{am}', 'fórmulas de apoio S..X da linha digitada, da anterior e da nova apontam para a própria '
                'linha (sem deslocamento)', f'$W$2:$W{r},' in fs[19] and f'$W$2:$W{r_novo},' in fs_novo[19]
                and f'$B$2:$B{r},' in fs[20] and f'$W$2:$W{r - 1},' in fs_ant[19],
                {'valores_S_T(ant,linha)': [t(ws.Cells(r - 1, 19).Value), t(ws.Cells(r - 1, 20).Value), t(ws.Cells(r, 19).Value), t(ws.Cells(r, 20).Value)], 'S_linha': fs[19], 'T_linha': fs[20], 'S_nova': fs_novo[19], 'S_anterior': fs_ant[19],
                 'T_anterior': fs_ant[20]})
        xl.EnableEvents = False

        # ------------------------------------------------------------ consolidar pelo botao
        a0 = audit_n()
        q.run('mEQA.AtualizarEQABase', teto=900)
        esperar()
        nb = eb.Cells(eb.Rows.Count, 1).End(-4162).Row
        base = eb.Range(f'A2:U{nb}').Value
        achou = {}
        for prov, rot, am, x, a, av in plano:
            ch = f'{prov}|{ano}|{rot}|{orig[prov]}|{am}'.upper()
            b = next((r for r in base if t(r[20]).upper() == ch), None)
            achou[am] = None if b is None else {'prov': t(b[0]), 'canon': t(b[4]), 'status': t(b[13]),
                                                  'bias': b[15], 'uso': t(b[19])}
        okb = all(achou[am] and achou[am]['prov'] == pv and achou[am]['canon'].upper() == A.upper()
                  and achou[am]['uso'] == 'SIM' and achou[am]['status'] == status(av)
                  and igual(achou[am]['bias'], (x - a) / a * 100) for pv, rot, am, x, a, av in plano)
        # resumo e desvios do Controllab (leem as colunas de apoio T e S)
        recalc()
        rs = q.ws('EQA.Controllab_Resumo')
        rs_rod = [t(v[0]) for v in rs.Range('A1:A60').Value if t(v[0])]
        dv = q.ws('EQA.Controllab_Desvios')
        dv_txt = [t(v[0]) for v in dv.Range('A1:A4').Value if t(v[0])]
        dv_am = [t(c) for row in dv.Range('A5:F20').Value for c in row if t(c).startswith('TQA52')]
        reg('F2', 'EQA.Controllab_Resumo lista a rodada digitada (2 amostras) e EQA.Controllab_Desvios lista a '
            'amostra Insatisfatória', 'TQA52 C1' in rs_rod and 'TQA52-03' in dv_am,
            {'rodadas_no_resumo': rs_rod[:12], 'desvios_cabecalho': dv_txt, 'desvios_amostras': dv_am})
        reg('D4a', 'botão Consolidar leva as 3 linhas digitadas à EQA_Base (provedor, canônico, ACEITO, Uso SIM, bias)',
            okb, {'base': achou, 'linhas_base': nb - 1})

        # ------------------------------------------------------------ oraculo proprio
        tabs = {}
        for prov, (aba, tab) in ABAS.items():
            ws = q.ws(aba)
            lo = ws.ListObjects(tab)
            r1 = lo.DataBodyRange.Row
            rN = r1 + lo.ListRows.Count - 1
            tabs[prov] = [list(r) for r in ws.Range(ws.Cells(r1, 1), ws.Cells(rN, 18)).Value]
        orc = {pv: oraculo(tabs, mapa, A, ano, pv) for pv in ABAS}
        espec = q.espec()
        ar = {t(a[0]).upper(): t(b[0]) for a, b in zip(espec.Range('A4:A43').Value, espec.Range('AR4:AR43').Value)}
        prov0 = ar.get(A.upper()) or 'CAP'
        E1 = est()

        def conf(Ex, pv, ref=None):
            dif, n = [], 0
            for i, row in enumerate(Ex):
                if t(row[0]).upper() != A.upper():
                    continue
                for c in ('G', 'T', 'AC', 'AD'):
                    n += 1
                    if not igual(row[ci[c]], orc[pv][c]):
                        dif.append((14 + i, c, row[ci[c]], orc[pv][c]))
                f, g = row[ci['F']], row[ci['G']]
                if num(f) and num(g):
                    n += 1
                    if not igual(row[ci['H']], 1.65 * f + abs(g)):
                        dif.append((14 + i, 'H', row[ci['H']], 1.65 * f + abs(g)))
                if ref is not None:
                    rr = ref[i]
                    K, L0, G0 = rr[ci['K']], rr[ci['L']], rr[ci['G']]
                    if num(K) and num(L0) and num(G0) and L0 > 0 and num(g):
                        cvp = (K - abs(G0)) / L0
                        esp = max(0.0, (K - abs(g)) / cvp)
                        n += 1
                        if not igual(row[ci['L']], esp, 1e-7):
                            dif.append((14 + i, 'L', row[ci['L']], esp))
            return n, dif

        n4, d4 = conf(E1, prov0, ref=E0)
        outros = [(14 + i, t(r0[0]), c) for i, (r0, r1) in enumerate(zip(E0, E1)) if t(r0[0]).upper() != A.upper()
                  for c in ('G', 'H', 'L', 'T', 'AC', 'AD') if not igual(r0[ci[c]], r1[ci[c]])]
        reg('D4b', f'Estatística do analito ({prov0}) = oráculo próprio das abas de digitação (G, T, AC, AD, ET; Sigma '
            'com o mesmo CVp); outros analitos inalterados', n4 > 0 and not d4 and not outros,
            {'analito': A, 'provedor': prov0, 'oraculo': orc, 'conferidas': n4, 'diferencas': d4[:8],
             'outros_mudaram': outros[:8]})

        # ------------------------------------------------------------ eqProvedor (R4/L4) nao muda o vies por analito
        cel_ep = q.nome('eqProvedor')
        ep0 = cel_ep.Value
        xl.EnableEvents = True
        cel_ep.Value = 'Controllab' if t(ep0).upper() != 'CONTROLLAB' else 'CAP'
        esperar()
        Eep = est()
        dep = [(14 + i, t(r0[0]), c) for i, (r0, r1) in enumerate(zip(E1, Eep))
               for c in ('G', 'H', 'L', 'T', 'AC', 'AD') if not igual(r0[ci[c]], r1[ci[c]])]
        cel_ep.Value = ep0
        esperar()
        xl.EnableEvents = False
        reg('D5a', 'trocar o eqProvedor global (Estatística) não muda vies/ET/Sigma de nenhum analito', not dep,
            {'eqProvedor': [t(ep0), t(Eep and 'trocado')], 'mudou': dep[:8]})

        # ------------------------------------------------------------ troca pelo Painel M4
        outro = 'Controllab' if prov0.upper() != 'CONTROLLAB' else 'CAP'
        pv_painel0 = {c: p.Range(c).Value for c in ('M4',)}
        p.Activate()
        esperar()
        a1 = audit_n()
        xl.EnableEvents = True
        erro = None
        try:
            p.Range('M4').Value = outro
            esperar()
        except Exception as ex_:  # noqa: BLE001
            erro = repr(ex_)
        xl.EnableEvents = False
        E2 = est()
        ar2 = {t(a[0]).upper(): t(b[0]) for a, b in zip(espec.Range('A4:A43').Value, espec.Range('AR4:AR43').Value)}
        _, tr = audit_tail(a1)
        n5, d5 = conf(E2, outro, ref=E1)
        outros5 = [(14 + i, t(r0[0]), c) for i, (r0, r1) in enumerate(zip(E1, E2)) if t(r0[0]).upper() != A.upper()
                   for c in ('G', 'H', 'L', 'T', 'AC', 'AD') if not igual(r0[ci[c]], r1[ci[c]])]
        ar_outros = [k for k in ar if k != A.upper() and ar[k] != ar2.get(k)]
        lA = [(14 + i, r[ci['G']], r[ci['H']], r[ci['L']]) for i, r in enumerate(E2) if t(r[0]).upper() == A.upper()]
        ok5 = (erro is None and ar2.get(A.upper()) == outro and not ar_outros and t(p.Range('M4').Value) == outro
               and str(p.Range('M4').Formula).startswith('=') and any('PROVEDOR_ALTERADO' in s for s in tr)
               and n5 > 0 and not d5 and not outros5)
        reg('D5b', f'Painel M4 {prov0} -> {outro}: AR do analito muda, M4 volta à fórmula, PROVEDOR_ALTERADO; vies/ET/'
            'Sigma do analito = oráculo do outro provedor; nenhum outro analito muda', ok5,
            {'erro': erro, 'AR': ar2.get(A.upper()), 'M4': t(p.Range('M4').Value), 'M4_antes': pv_painel0,
             'M4_formula': str(p.Range('M4').Formula)[:60], 'trilha': [s[:140] for s in tr if 'PROVEDOR' in s][-1:],
             'linhas_analito(G,H,L)': lA, 'conferidas': n5, 'diferencas': d5[:8], 'outros_mudaram': outros5[:8],
             'AR_outros_mudou': ar_outros})

        # ------------------------------------------------------------ Delete / valor invalido na M4
        if not bio:
            res = {}
            for rotulo, acao in (('delete', lambda: p.Range('M4').MergeArea.ClearContents()),
                                 ('XYZ', lambda: p.Range('M4').__setattr__('Value', 'XYZ')),
                                 ('minusculas', lambda: p.Range('M4').__setattr__('Value', outro.lower() if outro != 'CAP' else 'cap'))):
                a2 = audit_n()
                xl.EnableEvents = True
                acao()
                esperar()
                xl.EnableEvents = False
                recalc()
                ar3 = t(espec.Range('AR4:AR43').Cells(
                    [t(a[0]).upper() for a in espec.Range('A4:A43').Value].index(A.upper()) + 1, 1).Value)
                _, tr3 = audit_tail(a2)
                res[rotulo] = {'AR': ar3, 'M4': t(p.Range('M4').Value), 'M4_formula': str(p.Range('M4').Formula)[:12],
                               'trilha': [s[:100] for s in tr3 if 'PROVEDOR' in s]}
            E3 = est()
            igual3 = all(igual(a_, b_) for r0, r1 in zip(E2, E3) for a_, b_ in zip(r0, r1))
            okd = all(v['AR'] == outro and v['M4'] == outro and v['M4_formula'].startswith('=') and not v['trilha']
                      for v in res.values()) and igual3
            reg('D5c', 'Hema: Delete, "XYZ" e minúsculas na M4 não gravam nada (AR mantida, M4 volta à fórmula, sem '
                'trilha) e a Estatística não muda', okd, {'casos': res, 'estatistica_igual': igual3})

        # ------------------------------------------------------------ volta
        xl.EnableEvents = True
        p.Range('M4').Value = prov0
        esperar()
        xl.EnableEvents = False
        E4 = est()
        dif4 = [(14 + i, t(r0[0]), j) for i, (r0, r1) in enumerate(zip(E1, E4)) for j, (a_, b_) in enumerate(zip(r0, r1))
                if not igual(a_, b_)]
        reg('D5d', f'voltar a M4 para {prov0} restaura a Estatística inteira (A:AU)', not dif4, {'dif': dif4[:8]})
        # ampliacao: a JANELA (mCEQForm.SalvarCEQ) grava com as mesmas formulas de apoio deslocadas?
        campos = ['Controllab', 'TQA52 C2', str(ano), orig['Controllab'], 'TQA52-04', '99', '100', '', '', '', '',
                  'Satisfatório', '', '', '', MARCA, hoje.strftime('%d/%m/%Y')]
        rj = str(xl.Run(f"'{q.wb.Name}'!mCEQForm.SalvarCEQ", campos))
        wsC = q.ws(ABAS['Controllab'][0])
        lj = int(rj.split('|')[1]) if rj.startswith('OK|') else 0
        fj = t(wsC.Cells(lj, 19).Formula) if lj else ''
        fj_ant = t(wsC.Cells(lj - 1, 19).Formula) if lj else ''
        reg('F3', 'ampliação: linha gravada pela janela tem S (ordem_desvio) apontando para a própria linha',
            bool(lj) and f'$W$2:$W{lj},' in fj, {'retorno': rj, 'linha': lj, 'S_linha': fj, 'S_anterior': fj_ant})
    except Exception as ex_:  # noqa: BLE001
        reg('R99', 'execução sem exceção', False, {'erro': repr(ex_), 'trace': traceback.format_exc()[-1500:]})
    finally:
        try:
            xl.EnableEvents = False
        except Exception:  # noqa: BLE001
            pass
        q.fechar(salvar=False)
    with open(saida, 'w', encoding='utf-8') as f:
        json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [r for r in RES if r['resultado'] != 'PASS']
    print(f'=== {produto} repro_e52: {len(RES) - len(falhas)} PASS / '
          f'{sum(1 for r in RES if r["resultado"] == "FAIL")} FAIL / '
          f'{sum(1 for r in RES if r["resultado"] == "NAO_EXECUTADO")} NAO_EXECUTADO ===', flush=True)


if __name__ == '__main__':
    t0 = time.time()
    executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3])
    print(f'tempo {time.time() - t0:.0f}s')
