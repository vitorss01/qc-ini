# -*- coding: utf-8 -*-
"""QA do ADR-108 (09/12/2026, entrega 54): senha das abas fora do repositorio, mapa do CEQ = catalogo de analitos e aviso
do provedor no Painel. Roda numa COPIA instalada; nada e salvo.

Uso: python qa_adr108.py <Bioquimica|Hematologia> <copia_instalada.xlsm> [saida.json]

  S01 senha: toda aba protegida e a estrutura abrem com a senha nova; nenhuma abre com a anterior; o VBA instalado nao
      tem o marcador nem a senha anterior
  S02 catalogo x mapa: todo analito da aba Especificacoes tem linha CAP e Controllab no mapa (EQA_Base W:Y)
  S03 analito novo no catalogo (digitado com os eventos ligados, numa linha livre de A4:A43) entra sozinho no mapa com
      CAP e Controllab, uma vez so; MAPA_CEQ_SINCRONIZADO na trilha; rodar de novo = 0
  S04 aviso: analito com resultado no CAP -> M3 = rotulo; trocar para Controllab (sem resultado) -> M3 com o aviso;
      voltar -> rotulo; a escolha fica gravada na coluna AR como antes (ADR-107)
  S05 nada do mapa que ja existia muda ao sincronizar (linha a linha)
  R00 seguranca do teste: arquivo de entrada intacto
"""
import os
import sys
import time
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
sys.path.insert(0, os.path.join(AQUI, '..'))
import instalar_integracao as ii  # noqa: E402,F401
import senha_abas  # noqa: E402

ROTULO = 'Controle externo (EQA)'


def txt(v):
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return '' if v is None else str(v).strip()


def executar(produto, caminho, saida=None):
    hash0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    try:
        wb = q.wb
        xl = q.ex.xl

        def mapa():
            return [tuple(txt(x) for x in r) for r in wb.Worksheets('EQA_Base').Range('W2:Y201').Value]

        # S01 senha
        ruins, antigas = [], []
        for ws in wb.Worksheets:
            if not ws.ProtectContents:
                continue
            if senha_abas.SENHA_ANTIGA and senha_abas.SENHA_ANTIGA != senha_abas.SENHA:
                try:
                    ws.Unprotect(senha_abas.SENHA_ANTIGA)
                    antigas.append(ws.Name)
                    ws.Protect(senha_abas.SENHA_ANTIGA)
                except Exception:                      # noqa: BLE001
                    pass
            try:
                ws.Unprotect(senha_abas.SENHA)
                ws.Protect(senha_abas.SENHA, False, True, True, True)
            except Exception:                          # noqa: BLE001
                ruins.append(ws.Name)
        vba_ruim = []
        for c in wb.VBProject.VBComponents:
            cm = c.CodeModule
            t = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
            if senha_abas.PLACEHOLDER in t or (senha_abas.SENHA_ANTIGA and '"%s"' % senha_abas.SENHA_ANTIGA in t):
                vba_ruim.append(c.Name)
        reg('S01 senha nova em todas as abas; anterior recusada; VBA sem marcador nem senha anterior',
            not ruins and not antigas and not vba_ruim,
            {'nao_abrem_com_nova': ruins, 'abrem_com_antiga': antigas, 'vba': vba_ruim})

        espec = wb.Worksheets(str(q.run('mLotes.AbaEspec')))
        an = [txt(espec.Cells(r, 1).Value) for r in range(4, 44) if txt(espec.Cells(r, 1).Value)]
        m0 = mapa()
        ys = {(x[0].upper(), x[2].upper()) for x in m0 if any(x)}
        falta = [(p, a) for a in an for p in ('CAP', 'CONTROLLAB') if (p, a.upper()) not in ys]
        reg('S02 todo analito do catalogo tem CAP e Controllab no mapa', not falta, {'analitos': len(an), 'falta': falta[:8]})

        # S03 analito novo
        livre = next((r for r in range(4, 44) if not txt(espec.Cells(r, 1).Value)), None)
        if livre is None:
            reg('S03 analito novo entra no mapa', False, 'catalogo cheio (A4:A43): nao da para testar')
        else:
            al = wb.Worksheets('Audit_Log')
            a0 = al.Cells(al.Rows.Count, 1).End(-4162).Row
            prot = espec.ProtectContents
            espec.Unprotect(senha_abas.SENHA)
            xl.EnableEvents = True
            espec.Cells(livre, 1).Value = 'QA108 Analito'
            xl.EnableEvents = False
            m1 = mapa()
            novas = [x for x in m1 if x[2] == 'QA108 Analito']
            trilha = [txt(al.Cells(r, 7).Value) for r in range(a0 + 1, al.Cells(al.Rows.Count, 1).End(-4162).Row + 1)]
            n2 = int(q.run('mEQA.SincronizarMapaAnalitos') or 0)
            reg('S03 analito novo entra sozinho no mapa (CAP e Controllab, uma vez); trilha; de novo = 0',
                sorted(x[0] for x in novas) == ['CAP', 'Controllab'] and all(x[1] == 'QA108 Analito' for x in novas)
                and 'MAPA_CEQ_SINCRONIZADO' in trilha and n2 == 0,
                {'linhas': novas, 'trilha': trilha[-4:], 'segunda': n2})
            # S05 nada que existia mudou
            mud = [(i + 2, a, b) for i, (a, b) in enumerate(zip(m0, m1)) if any(a) and a != b]
            reg('S05 linhas que ja existiam no mapa nao mudam', not mud, mud[:5])
            if prot:
                espec.Protect(senha_abas.SENHA, False, True, True, True)

        # S04 aviso no Painel
        p = wb.Worksheets('Painel')
        base = wb.Worksheets('EQA_Base').Range('A2:E3000').Value
        com_cap = next((a for a in an if any(txt(r[0]) == 'CAP' and txt(r[4]).upper() == a.upper() for r in base)), None)
        sem_ctl = com_cap and not any(txt(r[0]) == 'Controllab' and txt(r[4]).upper() == com_cap.upper() for r in base)
        if not (com_cap and sem_ctl):
            reg('S04 aviso do provedor no Painel', False, {'com_cap': com_cap, 'sem_ctl': sem_ctl})
        else:
            p.Unprotect(senha_abas.SENHA)
            xl.EnableEvents = True
            p.Range('C3').Value = com_cap
            p.Range('M4').Value = 'CAP'
            xl.Calculate()
            r_cap = txt(p.Range('M3').Value)
            p.Range('M4').Value = 'Controllab'
            xl.Calculate()
            r_ctl = txt(p.Range('M3').Value)
            ar_ctl = txt(espec.Cells(4 + [a.upper() for a in an].index(com_cap.upper()), 44).Value)
            p.Range('M4').Value = 'CAP'
            xl.Calculate()
            r_volta = txt(p.Range('M3').Value)
            xl.EnableEvents = False
            reg('S04 aviso: CAP com dado = rotulo; Controllab sem dado = aviso; volta ao rotulo',
                r_cap == ROTULO and 'Controllab' in r_ctl and 'Sem resultados' in r_ctl and r_volta == ROTULO
                and ar_ctl == 'Controllab',
                {'analito': com_cap, 'cap': r_cap, 'controllab': r_ctl, 'volta': r_volta, 'AR_com_controllab': ar_ctl})
    except Exception as e:                             # noqa: BLE001
        reg('S99 Execucao interrompida', False, {'erro': repr(e)[:300], 'traceback': traceback.format_exc()[-1200:]})
    finally:
        q.fechar()
    reg('R00 arquivo de entrada intacto', sha256_arquivo(caminho) == hash0, hash0[:16])
    falhas = sum(1 for r in RES if r['resultado'] == 'FAIL')
    print(f'=== {produto} ADR-108 (senha, mapa do CEQ = analitos, aviso do provedor): '
          f'{len(RES) - falhas} PASS / {falhas} FAIL ===', flush=True)
    if saida:
        import json
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    return falhas


if __name__ == '__main__':
    t0 = time.time()
    falhas = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    print(f'tempo {time.time() - t0:.0f}s')
    sys.exit(1 if falhas else 0)
