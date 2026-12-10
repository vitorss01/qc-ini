# -*- coding: utf-8 -*-
"""QA do ADR-112 -- lote novo na aba Analitos: bloco padronizado no fim, botoes de abrir/recolher no lugar e no bloco
certo, sincronizado com o Painel e a LotesStore. Roda numa COPIA instalada; nada e salvo.

Uso: python qa_adr112.py <Bioquimica|Hematologia> <copia_instalada.xlsm> [saida.json]

  R01 RealinharBotoes: todo botao blkTgl_<h>/blkCIQ_<h> no cabecalho do SEU bloco (A<h> = LOTE), flutuante, texto do
      estado (abrir/recolher) -- repara os botoes que estavam ancorados nas linhas ocultas do bloco de cima
  N01 Novo lote (mApp.CadastrarLote): bloco anexado no fim (linha = ultimo + 54), recolhido, validade herdada, MESMA
      estrutura do 1o bloco (formulas, cores, formatacao condicional, mesclagens, validacoes), 2 botoes alinhados
  N02 Abrir o bloco de cima, abrir o novo, recolher, expandir todos, recolher todos: botoes sempre no cabecalho do
      seu lote e texto = estado
  N03 Ativar a aba realinha um botao deslocado
  N05 Clique: BlocoDoBotaoNome (nucleo do AlternarBloco/PreencherCIQDoBloco) devolve o bloco do proprio lote para todos
      os botoes; o botao do lote novo abre so o bloco novo; nomes invalidos -> 0
  N04 Painel H3 = lote novo: loteParam acompanha; Media/DP digitados no bloco (eventos ligados) -> LotesStore ->
      limites no bloco (M +- k DP) e o Painel sai de SEM MEDIA/DP no nivel digitado
  Y00 arquivo de entrada intacto
"""
import collections
import re
import json
import os
import sys
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..'))
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
from instalar_integracao import SENHA  # noqa: E402
import painel_layout  # noqa: E402

PASSO, R0 = 54, 2


def txt(v):
    return '' if v is None else str(v).strip()


OUTRA_ABA = re.compile(r"(?:'[^']+'|[\w\u00C0-\u017F]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")
REF = re.compile(r"(?<![A-Za-z_.\d\u00C0-\u017F])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])")


def normalizar(f, h):
    guard = []

    def prot(m):
        guard.append(m.group(0))
        return f'\x00{len(guard) - 1}\x00'
    f = OUTRA_ABA.sub(prot, f)
    f = REF.sub(lambda m: (f'{m.group(1)}{m.group(2)}{m.group(3)}{{{int(m.group(4)) - h}}}'
                           if h <= int(m.group(4)) <= h + 53 else m.group(0)), f)
    return re.sub(r'\x00(\d+)\x00', lambda m: guard[int(m.group(1))], f)


def executar(produto, caminho, saida):
    h0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    try:
        q.run('mSeguranca.ReprotectAll')
        xl, nlv = q.ex.xl, q.nlv
        ws, p = q.ws('Analitos'), q.ws('Painel')

        def blocos():
            h, d = R0, {}
            while txt(ws.Cells(h, 1).Value).upper() == 'LOTE':
                d[txt(ws.Cells(h, 2).Value)] = h
                h += PASSO
            return d

        def assinatura(h):
            rg = ws.Range(ws.Cells(h, 1), ws.Cells(h + 53, 56))
            # A1: referencias desta aba a linhas do bloco viram deslocamento do cabecalho; referencias a outra aba
            # (Especificacoes!A4, Configuracao!$C$26:$C$125) ficam como estao -- os dois blocos apontam o mesmo lugar
            forms = [[(normalizar(x, h) if isinstance(x, str) and x.startswith('=') else
                       ('' if (i, j) == (0, 1) or not isinstance(x, str) or re.fullmatch(r'-?[\d.,E+-]+', x.strip() or '0') else txt(x)))
                      # rotulos sim; numeros digitados (Media/DP, anos) e o codigo do lote (B do cabecalho) sao dados
                      for j, x in enumerate(row)] for i, row in enumerate(rg.Formula)]
            nform = sum(1 for row in forms for x in row if x.startswith('='))
            cores = collections.Counter(ws.Cells(r, c).Interior.Color for r in range(h, h + 54, 2)
                                        for c in range(1, 57, 2))
            merges = set()
            for r in range(h, h + 54):
                for c in (1, 2, 4, 6, 7, 10, 13, 15, 25, 32, 39, 47):
                    if ws.Cells(r, c).MergeCells:
                        a = ws.Cells(r, c).MergeArea
                        merges.add((a.Row - h, a.Column, a.Rows.Count, a.Columns.Count))
            nval = 0
            for r in (h + 4, h + 45):
                for c in (4, 5, 10):
                    try:
                        nval += 1 if ws.Cells(r, c).Validation.Type is not None else 0
                    except Exception:  # noqa: BLE001
                        pass
            return {'formulas': nform, 'formulas_e_rotulos': forms, 'cores': sorted(cores), 'fc': rg.FormatConditions.Count,
                    'merges': sorted(merges), 'validacoes': nval, 'altura_cab': ws.Rows(h).RowHeight}

        def desalinhados():
            ruins = []
            for s in ws.Shapes:
                if not (s.Name.startswith('blkTgl_') or s.Name.startswith('blkCIQ_')):
                    continue
                h = int(s.Name.split('_')[1])
                c0 = 9 if s.Name.startswith('blkTgl_') else 11
                if txt(ws.Cells(h, 1).Value).upper() != 'LOTE':
                    ruins.append((s.Name, 'nome nao e cabecalho'))
                    continue
                # dentro da linha do cabecalho do SEU lote (o Excel arredonda a posicao em ate ~1 pt quando ha linhas
                # ocultas logo acima) e na coluna certa
                topo, alt = ws.Rows(h).Top, ws.Rows(h).RowHeight
                if not (topo - 0.1 <= s.Top and s.Top + s.Height <= topo + alt + 0.1) or \
                        abs(s.Left - (ws.Cells(h, c0).Left + 3)) > 1.5:
                    ruins.append((s.Name, round(s.Top, 1), round(topo, 1)))
                elif s.Placement != 3:
                    ruins.append((s.Name, 'placement', s.Placement))
                elif s.Name.startswith('blkTgl_'):
                    esperado = 'abrir' if ws.Rows(h + 1).Hidden else 'recolher'
                    if esperado not in s.TextFrame2.TextRange.Text:
                        ruins.append((s.Name, 'texto', s.TextFrame2.TextRange.Text))
            return ruins

        def botoes_de(h):
            return sorted(s.Name for s in ws.Shapes if s.Name in (f'blkTgl_{h}', f'blkCIQ_{h}'))

        # ------------------------------------------------------------ R01
        antes = desalinhados()
        movidos = int(q.run('mLotesBlocos.RealinharBotoes', teto=120))
        depois = desalinhados()
        reg('R01 RealinharBotoes: cada botao no cabecalho do seu lote, flutuante, texto do estado', not depois,
            {'desalinhados_antes': antes[:6], 'movidos': movidos, 'desalinhados_depois': depois[:6]})

        # ------------------------------------------------------------ N01
        b0 = blocos()
        ult = max(b0.values())
        cod = 'QA112'
        r = txt(q.run('mApp.CadastrarLote', cod, '31/12/2027', teto=300))
        b1 = blocos()
        h = b1.get(cod)
        ref = assinatura(R0)
        nova = assinatura(h) if h else {}
        dif = [k for k in ref if ref[k] != nova.get(k)]
        amostra = []
        if 'formulas_e_rotulos' in dif:
            for i, (la, lb) in enumerate(zip(ref['formulas_e_rotulos'], nova['formulas_e_rotulos'])):
                for j, (x, y_) in enumerate(zip(la, lb)):
                    if x != y_ and len(amostra) < 4:
                        amostra.append((i, j + 1, x[:160], y_[:160]))
        reg('N01 Novo lote: bloco no fim, recolhido, validade herdada, mesma estrutura do 1o bloco, 2 botoes alinhados',
            r.startswith('OK|') and h == ult + PASSO and ws.Rows(h + 1).Hidden and
            txt(ws.Cells(h, 6).Value).startswith('2027-12-31') and not dif and
            botoes_de(h) == [f'blkCIQ_{h}', f'blkTgl_{h}'] and not desalinhados(),
            {'retorno': r, 'linha': h, 'esperada': ult + PASSO, 'validade': txt(ws.Cells(h, 6).Value),
             'diferencas': dif, 'amostra': amostra, 'formulas': (ref['formulas'], nova.get('formulas')), 'botoes': botoes_de(h),
             'desalinhados': desalinhados()[:4]})

        # ------------------------------------------------------------ N02
        passos = []
        for nome, macro, args in (('abrir o de cima', 'mLotesBlocos.AbrirBloco', (h - PASSO, True)),
                                  ('abrir o novo', 'mLotesBlocos.AbrirBloco', (h, True)),
                                  ('recolher o de cima', 'mLotesBlocos.AbrirBloco', (h - PASSO, False)),
                                  ('expandir todos', 'mLotesBlocos.ExpandirTodos', ()),
                                  ('recolher todos', 'mLotesBlocos.RecolherTodos', ())):
            q.run(macro, *args, teto=300)
            passos.append((nome, desalinhados()[:3]))
        reg('N02 Abrir/recolher (um, o de cima, todos): botoes sempre no cabecalho do seu lote, texto = estado',
            all(not d for _, d in passos), {'passos': passos})

        # ------------------------------------------------------------ N03
        sh = ws.Shapes(f'blkTgl_{h}')
        ws.Unprotect(SENHA)
        sh.Top = sh.Top - 400
        q.run('mSeguranca.ReprotectAll')
        deslocado = bool(desalinhados())
        p.Activate()
        ws.Activate()
        q.ex.esperar()
        reg('N03 Ativar a aba realinha um botao deslocado', deslocado and not desalinhados(),
            {'deslocado_antes': deslocado, 'depois': desalinhados()[:3]})

        # ------------------------------------------------------------ N05 clique (nucleo do AlternarBloco)
        q.run('mLotesBlocos.RecolherTodos', teto=300)
        cliques = []
        for hh in sorted(set(blocos().values())):
            for nm in (f'blkTgl_{hh}', f'blkCIQ_{hh}'):
                cliques.append((nm, int(q.run('mLotesBlocos.BlocoDoBotaoNome', nm, teto=60))))
        errados = [(nm, r_) for nm, r_ in cliques if r_ != int(nm.split('_')[1])]
        hb = int(q.run('mLotesBlocos.BlocoDoBotaoNome', f'blkTgl_{h}', teto=60))
        q.run('mLotesBlocos.AbrirBloco', hb, bool(ws.Rows(hb + 1).Hidden), teto=120)     # = AlternarBloco
        abriu_so_o_novo = (not ws.Rows(h + 1).Hidden) and all(ws.Rows(x + 1).Hidden for x in blocos().values() if x != h)
        invalidos = [int(q.run('mLotesBlocos.BlocoDoBotaoNome', nm, teto=60)) for nm in ('blkTgl_3', 'xyz', 'blkTgl_99999')]
        reg('N05 Clique: cada botao resolve o bloco do SEU lote pelo nome; o do lote novo abre so o bloco novo',
            not errados and abriu_so_o_novo and invalidos == [0, 0, 0] and not desalinhados(),
            {'botoes': len(cliques), 'errados': errados[:6], 'abriu_so_o_novo': abriu_so_o_novo, 'invalidos': invalidos})
        q.run('mLotesBlocos.AbrirBloco', h, False, teto=120)

        # ------------------------------------------------------------ N04
        q.run('mSeguranca.ReprotectAll')
        p.Activate()
        p.Range('H3').Value = "'" + cod
        q.ex.esperar()
        xl.Calculate()
        lp = txt(q.nome('loteParam').Value)
        nomes = [txt(v[0]) for v in q.espec().Range('A4:A43').Value]
        an = next(x for x in nomes if x)
        rw = h + 3 + nomes.index(an) + 1
        q.run('mLotesBlocos.AbrirBloco', h, True)
        ws.Cells(rw, 5).Value = 10.0
        q.ex.esperar()
        ws.Cells(rw, 6).Value = 0.5
        q.ex.esperar()
        xl.Calculate()
        st_m = q.run('mLotes.ValorDoLote', cod, an, 1, teto=60)
        st_s = q.run('mLotes.ValorDoLote', cod, an, 2, teto=60)
        lim = [ws.Cells(rw, 25 + k).Value for k in range(7)]
        lim_ok = all(isinstance(v, float) and abs(v - (10.0 + (k - 3) * 0.5)) < 1e-9 for k, v in enumerate(lim))
        xl.EnableEvents = False
        p.Range('B3').Value = nomes.index(an) + 1
        xl.EnableEvents = True
        q.run('mEstatistica.PainelMudou', teto=300)
        xl.Calculate()
        st = [txt(painel_layout.status_nivel(p, i)) for i in range(1, nlv + 1)]
        reg('N04 Painel H3 = lote novo; Media/DP digitados no bloco -> LotesStore -> limites no bloco -> Painel',
            lp == cod and st_m == 10.0 and st_s == 0.5 and lim_ok and st and not st[0].startswith('SEM M'),
            {'loteParam': lp, 'analito': an, 'store': (st_m, st_s), 'limites': lim, 'status': st})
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
    print(f'\n=== {produto} ADR-112 (lote novo na aba Analitos): {len(RES) - len(falhas)} PASS / {len(falhas)} FAIL ===',
          flush=True)
    return falhas


if __name__ == '__main__':
    f = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if f else 0)
