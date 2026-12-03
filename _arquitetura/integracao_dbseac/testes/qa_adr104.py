# -*- coding: utf-8 -*-
"""QA do ADR-104 (entrega 50). Roda numa COPIA instalada; nada e salvo.

Uso: python qa_adr104.py <Bioquimica|Hematologia> <copia_instalada.xlsm> [saida.json]

  F01 plano (VBA) = faixa institucional em todas as fronteiras +-1e-6 (oraculo proprio sobre a coluna Regras)
  F02 Cfg_PlanoQC!B2/J11:N11 (regras iluminadas) = a mesma faixa, com o Sigma do plano forcado em cada fronteira
  T01 nenhuma exibicao do Sigma diz Inadequado/Ruim/Inaceitavel (Painel, Cfg_PlanoQC, Estatistica); Bio A57 com sigma < 3
  E01 lista da ESPQ FONTE com as 4 opcoes
  E02 escolher "Sem especificacao": ETp/Sigma/N/run size "-", X = todas as regras do motor, todas iluminadas, aviso
  E03 so o analito escolhido muda; E04 voltar a fonte devolve tudo igual
  E05 blocos da aba Analitos: fonte nova e ETp "-"
  E06 topo do Painel segue a fonte sem ATUALIZAR (T50-2)     I02 fumaca do 078 sem especificacao (T50-1)
  I01 reaplicar 068 + 104 nao muda nada (idempotencia)     Y00 arquivo de entrada intacto
"""
import json
import os
import sys
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..'))
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
from instalar_integracao import SENHA  # noqa: E402

SEM = 'Sem especificação do CLIA ou VB'
TODAS = {True: ['1_3s', '2_2s', 'R_4s', '4_1s', '8x'], False: ['1_3s', '2of3_2s', 'R_4s', '3_1s', '6x']}
# linha da tabela (1 = sigma >= 6) pela regra institucional, escrita aqui de novo: oraculo independente do produto
PONTOS = [(6.000001, 1), (6.0, 1), (5.999999, 2), (5.000001, 2), (5.0, 3), (4.999999, 3), (4.000001, 3), (4.0, 4),
          (3.999999, 4), (3.0, 4), (2.999999, 5), (2.0, 5), (1.999999, 6), (0.0, 6)]


def regras(t):
    return sorted(x.strip() for x in str(t).split('/') if x.strip())


def executar(produto, caminho, saida):
    h0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    try:
        xl, bio = q.ex.xl, q.bio
        todas = sorted(TODAS[bio])
        p, e, c, s, an = q.ws('Painel'), q.ws('Estatística'), q.ws('Cfg_PlanoQC'), q.espec(), q.ws('Analitos')
        for w in (p, e, c, s, an):
            w.Unprotect(SENHA)
        xl.EnableEvents = False
        xl.Calculation = -4105

        dif = []
        for v, lin in PONTOS:
            r = regras(q.run('mPlanoQC.PlanoQC', v, 'REGRAS', teto=60))
            esp = regras(c.Range(f'D{3 + lin}').Value)
            if r != esp:
                dif.append((v, r, esp))
        reg('F01 Plano de CQ (VBA) segue a faixa institucional: 4,00 = Marginal, 5,00 = Bom, demais iguais', not dif,
            {'pontos': len(PONTOS), 'divergencias': dif[:4]})

        f_b1, dif, vis = c.Range('B1').Formula, [], []
        for v, lin in PONTOS:
            c.Range('B1').Value = v
            xl.Calculate()
            b2 = c.Range('B2').Value
            ilum = [x.Value for x in c.Range('J11:N11').Cells]
            esp = [x.Value for x in c.Range(f'J{3 + lin}:N{3 + lin}').Cells]
            if b2 != lin or ilum != esp:
                dif.append((v, b2, lin, ilum, esp))
            if bio and v < 3:
                vis.append(str(p.Range('A57').Value))
        c.Range('B1').Formula = f_b1
        xl.Calculate()
        reg('F02 Regras iluminadas no Painel (Cfg_PlanoQC B2/J11:N11) na mesma faixa do VBA', not dif,
            {'divergencias': dif[:4]})

        maus = []
        for w in (p, c, e):
            for termo in ('inadequad', 'inaceit', 'Ruim'):
                for li in (-4123, -4163):                  # formulas e valores
                    x = w.UsedRange.Find(What=termo, LookIn=li, LookAt=2)
                    if x is not None:
                        maus.append((w.Name, x.Address, str(x.Formula)[:80]))
        reg('T01 Nenhum "Inadequado/Ruim/Inaceitável" no retorno do Sigma; Bio A57 = INSATISFATÓRIO com sigma < 3',
            not maus and (not bio or (bool(vis) and all(t.startswith('DESEMPENHO INSATISFATÓRIO') for t in vis))),
            {'restos': maus[:5], 'A57': vis[:1]})

        lst = str(s.Range('S4').Validation.Formula1)
        reg('E01 ESPQ FONTE com as 4 opções', lst.replace(',', ';').split(';') == ['CLIA', 'VB', 'FAB', SEM], {'lista': lst})

        # o analito do Painel, mesmo que tenha ETp: a escolha do profissional prevalece sobre o numero cadastrado
        sel = str(q.wb.Names('selAnalito').RefersToRange.Value)
        ln = [r for r in range(4, 44) if str(s.Range(f'A{r}').Value or '') == sel][0]
        le = [r for r in range(14, 134) if str(e.Range(f'A{r}').Value or '') == sel]
        cols = ['I', 'K', 'L', 'M', 'X', 'Y', 'Z', 'AA']

        def foto():
            return [[e.Range(f'{k}{r}').Value for k in cols] for r in range(14, 134)]

        antes, f0 = foto(), s.Range(f'S{ln}').Value
        av = 'A57' if bio else 'A58'
        av0, il0 = p.Range(av).Value, [x.Value for x in c.Range('J11:N11').Cells]
        s.Range(f'S{ln}').Value = SEM
        xl.Calculate()
        q.ex.esperar()
        dep = foto()
        ruins = []
        for r in le:
            d = dict(zip(cols, dep[r - 14]))
            if d['I'] != SEM or any(d[k] != '-' for k in ('K', 'L', 'M', 'Y', 'Z', 'AA')) or regras(d['X']) != todas:
                ruins.append((r, d))
        il = [x.Value for x in c.Range('J11:N11').Cells]
        aviso = str(p.Range(av).Value)
        reg('E02 "Sem especificação": ETp, Sigma, classe, N e run size "-"; X = todas as regras; todas iluminadas; aviso',
            bool(le) and not ruins and il == [1.0] * 5 and aviso.startswith('SEM ESPECIFICAÇÃO DO CLIA OU VB'),
            {'analito': sel, 'linhas': le, 'ruins': ruins[:2], 'iluminadas': il, 'aviso': aviso})
        outros = [r for r in range(14, 134) if r not in le and dep[r - 14] != antes[r - 14]]
        reg('E03 Só o analito escolhido muda na Estatística', not outros, {'outras_linhas': outros[:5]})
        bl = [(r, an.Range(f'S{r}').Value, an.Range(f'T{r}').Value) for r in range(6, 46) if an.Range(f'A{r}').Value == sel]
        reg('E05 Bloco do lote na aba Analitos: fonte nova e ETp em uso "-"',
            bool(bl) and all(x[1] == SEM and x[2] == '-' for x in bl), {'bloco': bl})
        s.Range(f'S{ln}').Value = f0
        xl.Calculate()
        q.ex.esperar()
        reg('E04 Voltar à fonte original devolve tudo igual', foto() == antes and p.Range(av).Value == av0
            and [x.Value for x in c.Range('J11:N11').Cells] == il0, {'fonte': f0})

        # T50-2/T50-1 (Tester 03/12): como o profissional faz -- eventos ligados, e a opcao lida pelo motor no meio
        import instalar_adr078
        topo = lambda: [[x.Value for x in p.Range(f'{k}7:{k}9').Cells] for k in 'FIJ'] + [
            [x.Value for x in c.Range('J11:N11').Cells]]
        xl.EnableEvents = True
        q.run('mEstatistica.AtualizarEstatistica', teto=900)
        t0 = topo()
        s.Range(f'S{ln}').Value = SEM
        q.ex.esperar()
        t1 = topo()
        q.run('mEstatistica.AtualizarEstatistica', teto=900)   # o motor le as especificacoes com a opcao ativa
        try:
            instalar_adr078.fumaca(q.wb, q.ex, instalar_adr078.mapa(q.wb, 2 if bio else 3),
                                   2 if bio else 3, {})
            i02 = 'OK'
        except SystemExit as erro:
            i02 = str(erro)
        s.Range(f'S{ln}').Value = f0
        q.ex.esperar()
        t2 = topo()
        reg('E06 Topo do Painel (ETp, Sigma, classe e regras) segue a ESPQ FONTE na ida e na volta, sem ATUALIZAR DADOS',
            all(x in ('-', None, '') for x in t1[0] + t1[1]) and '-' in t1[0] and t1[3] == [1.0] * 5 and t2 == t0,
            {'antes': t0, 'opcao': t1, 'volta': t2})
        reg('I02 Fumaça do instalar_adr078 passa com o Painel em analito sem especificação (T50-1)', i02 == 'OK', {'r': i02})
        # E07: outras fontes, ida e volta, com troca de analito no meio; o ETp do topo = "ETp em uso" da aba Especificações
        import time
        outro_an = next(str(s.Range(f'A{r}').Value) for r in range(4, 44) if r != ln and s.Range(f'A{r}').Value
                        and isinstance(s.Range(f'T{r}').Value, (int, float)))
        col_et = next(k for k in range(1, 21) if str(s.Cells(3, k).Value or '').strip().upper().startswith('ETP EM USO'))
        r7, ok7, ts = {}, True, []
        for fonte in ('FAB', f0, 'VB', f0, SEM, f0):
            t = time.perf_counter()
            s.Range(f'S{ln}').Value = fonte
            ts.append(round(time.perf_counter() - t, 2))
            for nome in (None, outro_an, sel):                 # None = sem trocar de analito
                if nome:
                    p.Range('C3').Value = nome
                    q.ex.esperar()
                alvo = s.Cells(ln if nome != outro_an else [r for r in range(4, 44)
                                                            if str(s.Range(f'A{r}').Value or '') == outro_an][0], col_et).Value
                f7 = p.Range('F7').Value
                igual = f7 == alvo if isinstance(alvo, (int, float)) else f7 in ('-', None, '')
                if str(q.wb.Names('selAnalito').RefersToRange.Value) != (nome or sel) or not igual:
                    ok7 = False
                    r7[f'{fonte}/{nome}'] = (f7, alvo, str(q.wb.Names('selAnalito').RefersToRange.Value))
            if fonte == f0 and topo() != t0:
                ok7 = False
                r7[f'volta {len(ts)}'] = topo()
        reg('E07 FAB, VB e "Sem especificação", ida e volta, com troca de analito: topo do Painel = ETp em uso',
            ok7, {'ruins': r7, 'segundos_por_edicao': ts, 'outro': outro_an})
        xl.EnableEvents = False

        import instalar_adr068
        import instalar_adr104
        x0 = e.Range('X14').Formula
        instalar_adr068.dependentes(e, instalar_adr068.ultima_linha_tabela(e))
        x1 = e.Range('X14').Formula
        instalar_adr104.MUDANCAS.clear()
        instalar_adr104.plano(q.wb)
        instalar_adr104.painel(q.wb, bio)
        instalar_adr104.especificacoes(q.wb)
        instalar_adr104.estatistica(q.wb)
        reg('I01 Reaplicar 068 e 104 não muda nada (idempotente)',
            x0 == x1 == e.Range('X14').Formula and not instalar_adr104.MUDANCAS,
            {'mudancas': instalar_adr104.MUDANCAS[:5]})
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
    print(f'\n=== {produto} ADR-104 (plano, Insatisfatório, sem especificação): {len(RES) - len(falhas)} PASS / '
          f'{len(falhas)} FAIL ===', flush=True)
    return falhas


if __name__ == '__main__':
    f = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if f else 0)
