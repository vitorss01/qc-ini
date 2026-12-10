# -*- coding: utf-8 -*-
"""QA do ADR-111 -- "so a Media" pergunta o que fazer com o DP: 1 manter, 2 DP do LOTE ANTERIOR, 3 DP do periodo.
Roda numa COPIA instalada; nada e salvo.

Uso: python qa_adr111.py <Bioquimica|Hematologia> <copia_instalada.xlsm> [saida.json]

Pelo caminho real (secao B98/E98/G98 + mAlvosRef.AplicarAlvos / AplicarAlvosVarios com DefinirRespostasTeste).
Oraculo INDEPENDENTE: lote anterior = o cadastrado (regLoteCol) mais perto ANTES do lote com DP > 0 (mesmo de TESTE),
lido aqui; DP de TESTE = bit 2 em X..Z da LotesStore; Media/DP do periodo pelo calcular_alvos do aplicar_alvos_ciq.py.

  V00 pre-condicoes: lote com >= 3 analitos (chave unica, N >= 2 em todos os niveis) e lote anterior com DP
  S01 lote anterior sugerido = oraculo
  C01 lote anterior = o proprio lote: recusa, LotesStore intacta
  C02 lote anterior nao cadastrado: recusa, LotesStore intacta
  C03 cancelar na pergunta do DP: CANCELADO|dp, LotesStore intacta
  A01 varios analitos, so a Media + DP do lote anterior sugerido: Media = oraculo do periodo, DP = DP do anterior por
      analito e nivel; origem W "DP ... do lote anterior L (EXCECAO TEMPORARIA)"; marca EXCECAO no DP; aviso amarelo;
      trilha PARAMETRO_LOTE_DP_LOTE_ANTERIOR; outras linhas da LotesStore intactas
  B01 um analito, so a Media, opcao 1 (manter): DP igual ao de antes
  T01 DP de TESTE no lote anterior: a pergunta avisa; NAO = CANCELADO|dp e nada muda
  T02 DP de TESTE no lote anterior, SIM: e copiado e CONTINUA TESTE (bit 2) no lote; origem "(TESTE)"
  O01 opcao 3: Media e DP do periodo (= oraculo)
  Y00 arquivo de entrada intacto
"""
import collections
import datetime as dt
import json
import os
import sys
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..'))
sys.path.insert(0, os.path.join(AQUI, '..', '..', 'agentes', 'ferramentas'))
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
from instalar_integracao import SENHA  # noqa: E402
import aplicar_alvos_ciq as oraculo  # noqa: E402

R_ENT = 98


def txt(v):
    return oraculo.txt(v)


def U(v):
    return txt(v).upper()


def num(v):
    return oraculo.num(v)


def perto(a, b, tol=1e-9):
    return num(a) and num(b) and abs(float(a) - float(b)) <= tol * max(1.0, abs(float(b)))


def dia(v):
    return v.date() if isinstance(v, dt.datetime) else None


def lote_txt(v):
    s = txt(v)
    return s[:-2] if s.endswith('.0') else s


def executar(produto, caminho, saida):
    h0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    try:
        xl, nlv = q.ex.xl, q.nlv
        p = q.ws('Painel')
        ls = q.ws('LotesStore')

        def run(m, *a, teto=900):
            return q.run('mAlvosRef.' + m if '.' not in m else m, *a, teto=teto)

        def resp(s):
            run('DefinirRespostasTeste', s)

        def aud0():
            return int(q.run('mAuditoria.UltimaLinhaAudit', teto=60))

        def trilha(r0, acao):
            al = q.ws('Audit_Log')
            r1 = aud0()
            if r1 <= r0:
                return []
            return [l for l in al.Range(al.Cells(r0 + 1, 1), al.Cells(r1, 25)).Value
                    if txt(l[6]) == acao and txt(l[7]) == 'mAlvosRef']

        def secao(lote, ini, fim):
            xl.EnableEvents = False
            try:
                p.Range(f'B{R_ENT}').Value = lote
                p.Range(f'E{R_ENT}').Value = ini
                p.Range(f'G{R_ENT}').Value = fim
            finally:
                xl.EnableEvents = True

        def ult_ls():
            return ls.Cells(ls.Rows.Count, 16).End(-4162).Row

        def store():
            u = ult_ls()
            return {U(r[15]): (i, r) for i, r in enumerate(ls.Range(f'A2:AO{u}').Value, 2) if txt(r[15])}

        def foto_ls():
            u = ult_ls()
            return [tuple(r) for r in ls.Range(f'A2:AO{u}').Value]

        def dp_ant(st, lote, an, nv):
            """(DP, de_teste) do lote x analito x nivel, ou None sem DP > 0."""
            x = st.get(f'{U(lote)}|{U(an)}')
            if not x:
                return None
            r = x[1]
            v = r[2 + (nv - 1) * 2 + 1]
            if num(v) and float(v) > 0:
                return float(v), bool(oraculo.bit_val(r[23 + nv - 1]) & 2)
            return None

        def dp_valido(st, lote, an, nv):
            x = dp_ant(st, lote, an, nv)
            return x[0] if x else None

        def bit_lote(st, lote, an, nv):
            return oraculo.bit_val(st[f'{U(lote)}|{U(an)}'][1][23 + nv - 1])

        def V(lote, an, j):
            return q.run('mLotes.ValorDoLote', lote, an, j, teto=60)

        # ------------------------------------------------------------ V00 pre-condicoes
        if not run('SecaoInstalada', teto=60):
            raise RuntimeError('secao do ADR-102 nao instalada no Painel')
        rows = q.ler('tblCQ_Final')
        sim = [r for r in rows if U(r.get('PARTICIPA_ESTATISTICA')) == 'SIM' and num(r.get('RESULTADO'))]
        catalogo = [txt(v[0]) for v in q.espec().Range('A4:A43').Value if txt(v[0])]
        cat_u = {U(x): x for x in catalogo}
        st = store()
        chaves = collections.Counter(k for k in st)
        cont = collections.Counter((U(r['LOTE']), U(r['ANALITO']), int(float(r['NIVEL']))) for r in sim
                                   if txt(r.get('NIVEL')))
        cad = []
        for v in q.nome('regLoteCol').Value:
            s = lote_txt(v[0])
            if s and s not in cad:
                cad.append(s)

        def anterior(lote, nomes):
            if lote not in cad:
                return ''
            for t in reversed(cad[:cad.index(lote)]):
                if t != lote and any(dp_valido(st, t, an, nv) for an in nomes for nv in range(1, nlv + 1)):
                    return t
            return ''

        L = LA = None
        nomes = []
        for lt in reversed(cad):
            ans = [cat_u[a] for a in cat_u if chaves.get(f'{U(lt)}|{a}') == 1
                   and all(cont.get((U(lt), a, nv), 0) >= 2 for nv in range(1, nlv + 1))]
            ans = [a for a in ans if any(dp_valido(st, t, a, nv) for t in cad[:cad.index(lt)]
                                         for nv in range(1, nlv + 1))]
            if len(ans) >= 3:
                ant = anterior(lt, ans[:3])
                if ant and all(any(dp_valido(st, ant, a, nv) for nv in range(1, nlv + 1)) for a in ans[:3]):
                    L, LA, nomes = lt, ant, ans[:3]
                    break
        reg('V00 Pre-condicoes: lote com >= 3 analitos e lote anterior com DP', bool(L),
            {'lote': L, 'anterior': LA, 'analitos': nomes})
        if not L:
            return
        rs = {a: [r for r in sim if U(r['LOTE']) == U(L) and U(r['ANALITO']) == U(a)] for a in nomes}
        datas = sorted(d for a in nomes for d in (dia(r.get('DATA_HORA')) for r in rs[a]) if d)
        d_ini = dt.datetime.combine(datas[0], dt.time())
        d_fim = dt.datetime.combine(datas[-1], dt.time())

        def oraculo_an(a):
            c = oraculo.calcular_alvos(rs[a], nlv, n=10 ** 9, minimo=2)
            out = {}
            for nv in range(1, nlv + 1):
                x = c.get((U(L), U(a), nv))
                out[nv] = (x['n_lote'], x['media_periodo'], x['dp_periodo']) if x else (0, None, None)
            return out
        ora = {a: oraculo_an(a) for a in nomes}
        secao(L, d_ini, d_fim)
        rec = int(txt(run('LimitesNTexto', teto=60)).split('|')[0])

        # ------------------------------------------------------------ S01
        sug = txt(run('LoteAnteriorSugerido', L, nomes))
        reg('S01 Lote anterior sugerido = oraculo (cadastrado mais perto antes, DP valido)', sug == LA,
            {'sugerido': sug, 'oraculo': LA})

        # ------------------------------------------------------------ C01..C03
        f0 = foto_ls()
        resp(f'2|2|{L}')
        r1 = txt(run('AplicarAlvosVarios', '|'.join(nomes)))
        f1 = foto_ls()
        resp('2|2|ZZ_QA111_INEXISTENTE')
        r2 = txt(run('AplicarAlvosVarios', '|'.join(nomes)))
        f2 = foto_ls()
        resp('2|')
        r3 = txt(run('AplicarAlvosVarios', '|'.join(nomes)))
        f3 = foto_ls()
        resp('')
        reg('C01 Lote anterior = o proprio lote: recusa e nada muda', r1.startswith('ERRO|') and 'próprio lote' in r1
            and f1 == f0, {'retorno': r1[:120]})
        reg('C02 Lote anterior nao cadastrado: recusa e nada muda', r2.startswith('ERRO|') and
            'não está cadastrado' in r2 and f2 == f0, {'retorno': r2[:120]})
        reg('C03 Cancelar na pergunta do DP: CANCELADO|dp e nada muda', r3 == 'CANCELADO|dp' and f3 == f0,
            {'retorno': r3})

        # ------------------------------------------------------------ A01
        a_r0 = aud0()
        antes = foto_ls()
        st0 = store()
        tem_teste = any((dp_ant(st0, LA, a, nv) or (0, False))[1] for a in nomes for nv in range(1, nlv + 1))
        resp('2|2|PADRAO|' + ('SIM|' if tem_teste else '') + 'SIM|SIM')
        ra = txt(run('AplicarAlvosVarios', '|'.join(nomes)))
        aviso = txt(run('UltimoAviso'))
        resp('')
        st1 = store()
        div = []
        mudam = 0                                                   # DPs que de fato mudam -> 1 linha de trilha cada
        for a in nomes:
            for nv in range(1, nlv + 1):
                n_, m_, s_ = ora[a][nv]
                if n_ < 2 or not num(s_) or s_ <= 0:
                    continue                                        # nivel mantido: nada a conferir
                if not perto(V(L, a, 2 * nv - 1), m_):
                    div.append((a, nv, 'media', V(L, a, 2 * nv - 1), m_))
                dA = dp_ant(st0, LA, a, nv)
                esperado = dA[0] if dA else st0[f'{U(L)}|{U(a)}'][1][2 + (nv - 1) * 2 + 1]
                v0 = st0[f'{U(L)}|{U(a)}'][1][2 + (nv - 1) * 2 + 1]
                if dA and not (num(v0) and abs(float(v0) - dA[0]) < 1e-12):
                    mudam += 1
                if not (perto(V(L, a, 2 * nv), esperado) or (esperado in (None, '') and V(L, a, 2 * nv) in (None, ''))):
                    div.append((a, nv, 'dp', V(L, a, 2 * nv), esperado))
                if dA and bool(bit_lote(st1, L, a, nv) & 2) != dA[1]:
                    div.append((a, nv, 'bit TESTE do DP', bit_lote(st1, L, a, nv), dA[1]))
        w = txt(st1[f'{U(L)}|{U(nomes[0])}'][1][22])
        cond = txt(st1[f'{U(L)}|{U(nomes[0])}'][1][29])            # AA..: CONDICAO_N1 (LS_C_AUD1 = 27, +3)
        marcas = txt(run('MarcasTexto', cond)).split('|')
        tr = trilha(a_r0, 'PARAMETRO_LOTE_DP_LOTE_ANTERIOR')
        outras = [i for i, (x, y) in enumerate(zip(antes, foto_ls())) if x != y and
                  not any(U(x[15]) == f'{U(L)}|{U(a)}' for a in nomes)]
        reg('A01 So a Media + DP do lote anterior: Media = oraculo, DP = do anterior por analito e nivel; origem, marca '
            'EXCECAO, aviso amarelo, trilha; outras linhas intactas',
            ra.startswith(f'OK|{len(nomes)}|0|') and not div and f'lote anterior {LA}' in w and
            'EXCECAO TEMPORARIA' in w and marcas[1] == 'EXCECAO' and bool(run('OrigemTemporaria', w)) and
            len(tr) == mudam and not outras and f'DP copiado do lote anterior {LA}' in aviso,
            {'retorno': ra[:80], 'div': div[:4], 'W': w[-140:], 'cond': cond, 'trilha': len(tr), 'trilha_esperada': mudam, 'outras': outras[:3],
             'aviso': aviso[:200]})

        # ------------------------------------------------------------ B01 manter
        a0 = nomes[0]
        xl.EnableEvents = False
        p.Range('B3').Value = catalogo.index(a0) + 1
        xl.EnableEvents = True
        q.run('mEstatistica.PainelMudou', teto=300)
        dp_antes = [V(L, a0, 2 * nv) for nv in range(1, nlv + 1)]
        resp('2|1|SIM|SIM')
        rb = txt(run('AplicarAlvos'))
        resp('')
        dp_dep = [V(L, a0, 2 * nv) for nv in range(1, nlv + 1)]
        reg('B01 Um analito, so a Media, opcao 1 (manter): DP igual', rb.startswith('OK|') and dp_antes == dp_dep and
            'DPANT' not in rb, {'retorno': rb[:80], 'antes': dp_antes, 'depois': dp_dep})

        # ------------------------------------------------------------ T01/T02 DP de TESTE no lote anterior
        # o DP do lote atual recebe antes um valor conhecido (opcao 3 = DP do periodo) para provar a troca
        resp('2|3|SIM|SIM')
        run('AplicarAlvos')
        resp('')
        rA = store()[f'{U(LA)}|{U(a0)}'][0]
        niveis_ant = [nv for nv in range(1, nlv + 1) if dp_ant(store(), LA, a0, nv) and ora[a0][nv][0] >= 2
                      and num(ora[a0][nv][2]) and ora[a0][nv][2] > 0]
        nvT = niveis_ant[0]
        ls.Unprotect(SENHA)
        bit0 = ls.Cells(rA, 24 + nvT - 1).Value
        ls.Cells(rA, 24 + nvT - 1).Value = oraculo.bit_val(bit0) | 2
        ls.Protect(SENHA, False, True, True, True)
        q.run('mLotes.InvalidarLotes', teto=60)
        fT = foto_ls()
        resp(f'2|2|{LA}|NAO')
        rt1 = txt(run('AplicarAlvos'))
        pT = txt(run('UltimaPergunta'))
        resp('')
        reg('T01 DP de TESTE no lote anterior: a pergunta avisa; NAO = CANCELADO|dp e nada muda',
            rt1 == 'CANCELADO|dp' and 'TESTE' in pT and foto_ls() == fT, {'retorno': rt1, 'pergunta': pT[:160]})
        resp(f'2|2|{LA}|SIM|SIM|SIM')
        rt2 = txt(run('AplicarAlvos'))
        resp('')
        st2 = store()
        divT = [nv for nv in niveis_ant if not perto(V(L, a0, 2 * nv), dp_ant(st2, LA, a0, nv)[0])
                or bool(bit_lote(st2, L, a0, nv) & 2) != dp_ant(st2, LA, a0, nv)[1]]
        wT = txt(st2[f'{U(L)}|{U(a0)}'][1][22])
        reg('T02 DP de TESTE copiado (SIM) continua TESTE (bit 2) no lote; origem "(TESTE)"',
            rt2.startswith('OK|') and not divT and bool(bit_lote(st2, L, a0, nvT) & 2) and f'N{nvT} (TESTE)' in wT,
            {'retorno': rt2[:90], 'nivel_teste': nvT, 'divergentes': divT, 'W': wT[-120:]})

        # ------------------------------------------------------------ O01 opcao 3 = Media e DP do periodo
        resp('2|3|SIM|SIM')
        ro = txt(run('AplicarAlvos'))
        resp('')
        divO = [(nv, V(L, a0, 2 * nv), ora[a0][nv][2]) for nv in range(1, nlv + 1)
                if ora[a0][nv][0] >= 2 and num(ora[a0][nv][2]) and ora[a0][nv][2] > 0
                and not perto(V(L, a0, 2 * nv), ora[a0][nv][2])]
        reg('O01 Opcao 3: Media e DP do periodo (= oraculo)', ro.startswith('OK|') and ro.split('|')[4] == 'MEDIA+DP'
            and not divO, {'retorno': ro[:90], 'div': divO, 'rec': rec})
    except Exception as e:  # noqa: BLE001
        reg('X99 Excecao', False, {'erro': repr(e), 'tb': traceback.format_exc()[-1500:]})
    finally:
        q.fechar(salvar=False)
    h1 = sha256_arquivo(caminho)
    reg('Y00 Arquivo de entrada intacto (SHA-256)', h0 == h1, {'antes': h0[:16], 'depois': h1[:16]})
    if saida:
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [r for r in RES if r['resultado'] == 'FAIL']
    print(f'\n=== {produto} ADR-111 (so a Media + DP do lote anterior): {len(RES) - len(falhas)} PASS / '
          f'{len(falhas)} FAIL ===', flush=True)
    return falhas


if __name__ == '__main__':
    f = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if f else 0)
