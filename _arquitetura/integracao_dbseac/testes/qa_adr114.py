# -*- coding: utf-8 -*-
"""QA do ADR-114 (11/12/2026, pedidos do usuario). Roda numa COPIA instalada; nada e salvo.

Uso: python qa_adr114.py <Bioquimica|Hematologia> <copia_instalada.xlsm> [saida.json]

  L01 Configuração: G25 "QC não monitorado por esse sistema" com quebra de linha e linha 25 alta; G26:G125 destravada,
      lista "X"; G25/C26 travadas
  L02 Lote sem validade: aparece no aviso (LotesSemValidade/TextoAvisoValidade); marcado X (eventos ligados, como o
      usuario) sai do aviso e a trilha registra LOTE_NAO_MONITORADO; desmarcado volta e registra LOTE_MONITORADO
  L03 Valor diferente de X na coluna G (colagem) e apagado; o lote continua cobrado
  L04 O lote marcado continua no cadastro e na lista de lotes (lstLotes): so a validade deixa de ser cobrada
  L05 Delete numa G ja vazia nao gera evento na trilha; X numa linha sem lote e apagado
  C01 Painel: Insatisfatorio (sigma < 3) rosa claro com letra escura em I7, na Classe Sigma e na legenda; O4 < 3 idem;
      as outras 4 faixas e a Estatística L14 (sigma < 3) com as cores de antes
  V01 InativarPontoUI guarda e devolve a vista (checagem de FONTE do repositorio: GuardarVista antes, VoltarVista em toda saida)
  Y00 arquivo de entrada intacto
"""
import json
import os
import sys
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..'))
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
import painel_layout  # noqa: E402
import instalar_adr101 as a101  # noqa: E402

CFG = 'Configuração'
TITULO = 'QC não monitorado por esse sistema'


def txt(v):
    return '' if v is None else str(v).strip()


def executar(produto, caminho, saida):
    h0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    try:
        xl = q.ex.xl
        ws = q.ws(CFG)
        al = q.ws('Audit_Log')

        def aud0():
            return al.Cells(al.Rows.Count, 1).End(-4162).Row

        def eventos(r0):
            return [txt(al.Cells(r, 7).Value) for r in range(r0 + 1, aud0() + 1)]

        def sem_val():
            r = txt(q.run('mLotes.LotesSemValidade', teto=60))
            return r.split('|', 1)[1].split(';') if '|' in r and r.split('|', 1)[1] else []

        # ---------------------------------------------------------------- L01
        g = ws.Range('G26:G125')
        try:
            f1 = txt(ws.Range('G26').Validation.Formula1)
        except Exception:                                   # noqa: BLE001
            f1 = ''
        reg('L01 Configuração G25 título com quebra, linha 25 alta; G26:G125 livre com lista X; G25/C26 travadas',
            txt(ws.Range('G25').Value) == TITULO and bool(ws.Range('G25').WrapText) and ws.Rows(25).RowHeight >= 45
            and g.Locked is False and f1 == 'X' and ws.Range('G25').Locked is True and ws.Range('C26').Locked is True,
            {'G25': txt(ws.Range('G25').Value), 'wrap': ws.Range('G25').WrapText, 'alt25': ws.Rows(25).RowHeight,
             'G_livre': g.Locked, 'lista': f1})

        # ---------------------------------------------------------------- L02 / L03 / L04
        linha = next(r for r in range(26, 126) if txt(ws.Cells(r, 3).Value) and not txt(ws.Cells(r, 7).Value))
        v3 = ws.Cells(linha, 3).Value
        lote = str(int(v3)) if isinstance(v3, float) and v3 == int(v3) else txt(v3)
        xl.EnableEvents = False
        ws.Cells(linha, 4).Value = None                     # sem validade (copia: nada e salvo)
        a0 = sem_val()
        txt0 = txt(q.run('mLotes.TextoAvisoValidade', teto=60))
        r0 = aud0()
        xl.EnableEvents = True                              # como o usuario: o Worksheet_Change da Configuração
        ws.Cells(linha, 7).Value = 'x'
        q.ex.esperar()
        xl.EnableEvents = False
        a1 = sem_val()
        txt1 = txt(q.run('mLotes.TextoAvisoValidade', teto=60))
        g1 = txt(ws.Cells(linha, 7).Value)
        ev1 = eventos(r0)
        lst = [txt(c.Value) for c in ws.Range('AB2:AB101').Cells]
        r1 = aud0()
        xl.EnableEvents = True
        ws.Cells(linha, 7).Value = None
        q.ex.esperar()
        xl.EnableEvents = False
        a2 = sem_val()
        ev2 = eventos(r1)
        reg('L02 lote sem validade: X tira do aviso (LOTE_NAO_MONITORADO na trilha); desmarcar devolve (LOTE_MONITORADO)',
            lote in a0 and bool(txt0) and lote not in a1 and (len(a1) > 0) == bool(txt1) and g1 == 'X' and lote in a2
            and 'LOTE_NAO_MONITORADO' in ev1 and 'LOTE_MONITORADO' in ev2,
            {'lote': lote, 'linha': linha, 'antes': a0[:8], 'marcado': a1[:8], 'desmarcado': a2[:8], 'G': g1,
             'trilha': [ev1[-3:], ev2[-3:]]})
        i0 = xl.Interactive
        xl.Interactive = False                              # o aviso do valor invalido e MsgBox so com gente
        xl.EnableEvents = True
        ws.Cells(linha, 7).Value = 'SIM'
        q.ex.esperar()
        xl.EnableEvents = False
        g3 = txt(ws.Cells(linha, 7).Value)
        reg('L03 valor diferente de X na coluna G é apagado; o lote continua cobrado',
            g3 == '' and lote in sem_val(), {'G': g3})
        # L05: Delete numa G ja vazia nao gera evento; X numa linha sem lote e apagado
        r5 = aud0()
        xl.EnableEvents = True
        ws.Cells(linha, 7).Value = None
        q.ex.esperar()
        vazia = next(r for r in range(125, 25, -1) if not txt(ws.Cells(r, 3).Value))
        ws.Cells(vazia, 7).Value = 'X'
        q.ex.esperar()
        xl.EnableEvents = False
        xl.Interactive = i0
        ev5 = eventos(r5)
        g5 = txt(ws.Cells(vazia, 7).Value)
        reg('L05 sem mudança de estado não há evento na trilha; X em linha sem lote é apagado',
            not any(x.startswith('LOTE_') and 'MONITORADO' in x for x in ev5) and g5 == '',
            {'eventos': ev5[-3:], 'linha_sem_lote': vazia, 'G': g5})
        reg('L04 o lote marcado continua no cadastro e na lista de lotes (lstLotes)',
            txt(ws.Cells(linha, 3).Value) != '' and any(x in (lote, txt(v3)) for x in lst), {'lote': lote, 'lstLotes': lst[:6]})

        # ---------------------------------------------------------------- C01
        p, e = q.ws('Painel'), q.ws('Estatística')
        fundo, fonte = a101.PAINEL_INSATISF
        verm = (a101.FAIXAS[-1][4], a101.FAIXAS[-1][5])
        K = painel_layout.col_classe(p)

        def ultima(rg):
            fcs = rg.FormatConditions
            return [(fcs(i).Interior.Color, fcs(i).Font.Color) for i in range(1, fcs.Count + 1)]
        i7, k7, l14 = ultima(p.Range('I7')), ultima(p.Range(f'{K}7')), ultima(e.Range('L14'))
        leg = (p.Range('W7').Interior.Color, p.Range('W7').Font.Color)
        o4 = [(fc.Interior.Color, fc.Font.Color, txt(fc.Formula1)) for fc in
              (p.Range('O4').FormatConditions(i) for i in range(1, p.Range('O4').FormatConditions.Count + 1))
              if '<3' in txt(fc.Formula1).replace(' ', '')]
        outras = [(f[4], f[5]) for f in a101.FAIXAS[:-1]]
        reg('C01 Painel: Insatisfatório rosa claro e letra escura (I7, Classe, legenda W7, O4<3); outras faixas e Estatística como antes',
            len(i7) == 5 and i7[-1] == (fundo, fonte) and k7[-1] == (fundo, fonte) and leg == (fundo, fonte)
            and i7[:4] == outras and l14[-1] == verm and l14[:4] == outras and o4 and all(x[:2] == (fundo, fonte) for x in o4),
            {'I7': i7, 'classe': k7[-1:], 'W7': leg, 'O4': o4, 'L14': l14[-1:]})

        # ---------------------------------------------------------------- V01 (fonte)
        src = open(os.path.join(AQUI, '..', 'src', 'bio' if produto.lower().startswith('bio') else 'hema', 'mUI.bas'),
                   encoding='utf-8').read()
        ui = src[src.find('Public Function InativarPontoUI'):]
        ui = ui[:ui.find('End Function')]
        reg('V01 InativarPontoUI guarda a vista antes e devolve em toda saída (OK, cancelado, erro)',
            ui.find('GuardarVista') < ui.find('InativarPontoNucleo') and ui.count('VoltarVista') == 2
            and 'Private Sub VoltarVista' in src, {'voltas': ui.count('VoltarVista')})
    except Exception as ex_:  # noqa: BLE001
        reg('X99 Exceção', False, {'erro': repr(ex_), 'tb': traceback.format_exc()[-1500:]})
    finally:
        q.fechar(salvar=False)
    h1 = sha256_arquivo(caminho)
    reg('Y00 Arquivo de entrada intacto (SHA-256)', h0 == h1, {'antes': h0[:16], 'depois': h1[:16]})
    if saida:
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [r for r in RES if r['resultado'] == 'FAIL']
    print(f'\n=== {produto} ADR-114 (lote não monitorado, cor, fica no Painel): {len(RES) - len(falhas)} PASS / '
          f'{len(falhas)} FAIL ===', flush=True)
    return falhas


if __name__ == '__main__':
    f = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if f else 0)
