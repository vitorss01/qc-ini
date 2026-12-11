# -*- coding: utf-8 -*-
"""QA do ADR-113 (QCs) -- profissionais registrados pelo Power Query do cadastro central e Liberacao por corrida.
Roda numa COPIA instalada; nada e salvo no QC. O cadastro central de TESTE e uma copia do arquivo real (pasta
temporaria) com tres profissionais QA_* acrescentados (senhas de TESTE; imagem copiada de uma linha existente).
Nenhum login real e impresso.

Uso: python qa_adr113.py <Bioquimica|Hematologia> <copia_instalada.xlsm> <saida.json> [--central <central.xlsm>]

  P01 aba "Profissionais Registrados" (titulo completo na A1): sem nada da aba Usuarios antiga (usuarios locais,
      botao e nomes cad*); Usuarios_Central removida; sessao em Cfg_Integracao; hash oculto; botao ATUALIZAR
      PROFISSIONAIS na aba e na tela de login; tela de login sem usuario pre-preenchido
  P02 ATUALIZAR PROFISSIONAIS: a tabela = o central (mesmos logins, nomes, cargos, hashes e situacoes, na ordem);
      imagem dentro da celula em toda linha que tem imagem no central; Audit_Log PROFISSIONAIS_ATUALIZADOS
  P03 cadastro novo no central aparece na proxima atualizacao; central indisponivel: ERRO e a tabela anterior fica
  P04 login pela tabela: TECNICO e ANALISTA entram com o papel do cargo; senha errada e INATIVO nao entram
  P05 Liberacao INICIADO por TECNICO (duplo clique = AssinarCom): C nome completo, D data e hora (agora), E imagem,
      I login; FINALIZADO por TECNICO recusado (F:H vazias); FINALIZADO por ANALISTA: F, G, H, J; trilha ASSINATURA_*
  P06 a lista de corridas atualizada sem mudanca de linha nao apaga as imagens; LiberStore guarda nome, data e login
      (sem valor de erro) e a troca do lote em uso ida e volta devolve nome, data e imagem
  P07 modulo da aba Liberação: duplo clique em C:E = INICIADO, F:H = FINALIZADO
  Y00 arquivo de entrada intacto
"""
import datetime as dt
import hashlib
import json
import os
import shutil
import sys
import tempfile
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
from qa_final import QA, reg, RES, sha256_arquivo  # noqa: E402
from qa_inativar_ux import cfg_gravar  # noqa: E402
sys.path.insert(0, os.path.join(AQUI, '..'))
import instalar_integracao as ii  # noqa: E402

ABA, TAB = 'Profissionais Registrados', 'tblProfissionais'
TITULO = 'PROFISSIONAIS REGISTRADOS NO GERENCIAMENTO DE DADOS DE CONTROLE DE QUALIDADE'
ARQ = 'QC_INI_cadastrar usuários.xlsm'
TEC, ANA, INAT, NOVO = 'QA_TEC_113', 'QA_ANA_113', 'QA_INAT_113', 'QA_NOVO_113'
S_TEC, S_ANA = 'QaTec#2113a', 'QaAna#2113b'


def pbkdf2(senha, it=310000):
    salt = os.urandom(16)
    return f'pbkdf2_sha256${it}${salt.hex()}${hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), salt, it).hex()}'


def central_de_teste(origem, pasta):
    dst = os.path.join(pasta, ARQ)
    shutil.copy2(origem, dst)
    return dst


def tabela_central(wc):
    """tb_registro_usuários da copia de teste, com a aba desprotegida (o central de producao vem protegido)."""
    ws = wc.Worksheets('REGISTRO_DE_USUÁRIOS')
    for sx in ii.senha_abas.SENHAS_ACEITAS:
        try:
            ws.Unprotect(sx)
            break
        except Exception:
            pass
    return ws.ListObjects('tb_registro_usuários')


def rich(c):
    try:
        return bool(c.HasRichDataType)
    except Exception:
        return False


def executar(produto, caminho, saida, central=None):
    h0 = sha256_arquivo(caminho)
    pasta = tempfile.mkdtemp(prefix='qa113_')
    central = central or os.path.join(os.environ.get('QC_RAIZ') or os.path.join(AQUI, '..', '..', '..'), ARQ)
    cen = central_de_teste(os.path.abspath(central), pasta)
    q = QA(produto, caminho)
    xl = q.ex.xl
    try:
        wb = q.wb
        # ---------------------------------------------------------------- central de teste
        wc = xl.Workbooks.Open(cen, 0)
        loc = tabela_central(wc)
        img_src = next((loc.DataBodyRange.Cells(i, 5) for i in range(1, loc.ListRows.Count + 1)
                        if rich(loc.DataBodyRange.Cells(i, 5))), None)
        for lg, nome, cargo, h, sit in ((TEC, 'QA Técnico Cento e Treze', 'Técnico de Laboratório', pbkdf2(S_TEC), 'ATIVO'),
                                        (ANA, 'QA Analista Cento e Treze', 'Analista de Laboratório', pbkdf2(S_ANA), 'ATIVO'),
                                        (INAT, 'QA Inativo', 'Analista de Laboratório', pbkdf2(S_ANA), 'INATIVO')):
            lr = loc.ListRows.Add()
            lr.Range.Cells(1, 1).Value = nome
            lr.Range.Cells(1, 2).Value = lg
            lr.Range.Cells(1, 3).Value = cargo
            lr.Range.Cells(1, 4).NumberFormat = '@'
            lr.Range.Cells(1, 4).Value = h
            lr.Range.Cells(1, 6).Value = 'CRBM QA'
            lr.Range.Cells(1, 7).Value = sit
            if img_src is not None and lg != INAT:
                img_src.Copy(lr.Range.Cells(1, 5))
        xl.CutCopyMode = False
        cent = [[('' if x is None else str(x).strip()) for x in r] for r in loc.DataBodyRange.Value]
        com_img = sum(1 for i in range(1, loc.ListRows.Count + 1) if rich(loc.DataBodyRange.Cells(i, 5)) or
                      str(loc.DataBodyRange.Cells(i, 5).Value or '').strip())
        wc.Save()
        wc.Close(False)
        cfg_gravar(q, 'CAMINHO_USUARIOS', cen)

        # ---------------------------------------------------------------- P01
        ws = q.ws(ABA)
        abas = [w.Name for w in wb.Worksheets]
        nomes = [n.Name for n in wb.Names]
        txt_aba = ' '.join(str(x) for r in (ws.UsedRange.Value or ()) for x in (r if isinstance(r, tuple) else (r,)) if x)
        lg_ws = q.ws('Login')
        ok1 = (ws.Range('A1').Value == TITULO and 'Usuarios' not in abas and 'Usuarios_Central' not in abas
               and 'QCINI' not in txt_aba and not any(n.startswith('cad') for n in nomes)
               and 'btnCad' not in [s.Name for s in ws.Shapes] and 'btnAtualizarProf' in [s.Name for s in ws.Shapes]
               and 'btnAtualizarProf' in [s.Name for s in lg_ws.Shapes]
               and all('Cfg_Integracao' in wb.Names(n).RefersTo for n in ('currentUser', 'currentPapel'))
               and ws.Columns(4).Hidden and not str(q.nome('loginUser').Value or ''))
        reg('P01 aba Profissionais Registrados limpa e no lugar da Usuarios; sessão em Cfg_Integracao; botões', ok1,
            {'A1': ws.Range('A1').Value, 'abas_antigas': [a for a in ('Usuarios', 'Usuarios_Central') if a in abas],
             'cad': [n for n in nomes if n.startswith('cad')], 'loginUser': q.nome('loginUser').Value})

        # ---------------------------------------------------------------- P02
        al = q.ws('Audit_Log')
        m0 = al.Cells(al.Rows.Count, 1).End(-4162).Row
        t0 = dt.datetime.now()
        r2 = str(q.run('mUsuariosCentral.AtualizarProfissionais', teto=600))
        seg2 = (dt.datetime.now() - t0).total_seconds()
        lo = ws.ListObjects(TAB)
        tab = [[('' if x is None else str(x).strip()) for x in r] for r in lo.DataBodyRange.Value]
        cab = [c.Name for c in lo.ListColumns]
        imgs = sum(1 for i in range(1, lo.ListRows.Count + 1) if rich(lo.DataBodyRange.Cells(i, 5)))
        so_txt = lambda L: [[r[0], r[1], r[2], r[3], r[5], r[6]] for r in L if r[1]]   # noqa: E731
        acoes = [al.Cells(r, 7).Value for r in range(m0 + 1, al.Cells(al.Rows.Count, 1).End(-4162).Row + 1)]
        ok2 = (r2.startswith('OK|') and cab == ['FUNCIONÁRIO', 'LOGIN', 'CARGO', 'SENHA_HASH', 'ASSINATURA', 'CONSELHO',
                                                 'SITUAÇÃO'] and so_txt(tab) == so_txt(cent) and imgs == com_img
               and 'PROFISSIONAIS_ATUALIZADOS' in acoes)
        reg('P02 ATUALIZAR PROFISSIONAIS: tabela = central (texto e hash) e imagens dentro da célula', ok2,
            {'retorno': r2[:80], 'segundos': round(seg2, 1), 'linhas': [len(tab), len(cent)], 'imagens': [imgs, com_img],
             'colunas': cab, 'iguais': so_txt(tab) == so_txt(cent)})

        # ---------------------------------------------------------------- P03
        wc = xl.Workbooks.Open(cen, 0)
        loc = tabela_central(wc)
        lr = loc.ListRows.Add()
        lr.Range.Value = (('QA Novo', NOVO, 'Técnico de Laboratório', '', None, '', 'ATIVO'),)
        wc.Save()
        wc.Close(False)
        r3 = str(q.run('mUsuariosCentral.AtualizarProfissionais', teto=600))
        tem_novo = any(str(r[1]) == NOVO for r in lo.DataBodyRange.Value)
        n3 = lo.ListRows.Count
        cfg_gravar(q, 'CAMINHO_USUARIOS', os.path.join(pasta, 'nao_existe.xlsm'))
        r3b = str(q.run('mUsuariosCentral.AtualizarProfissionais', teto=600))
        fica = lo.ListRows.Count == n3 and any(str(r[1]) == NOVO for r in lo.DataBodyRange.Value)
        cfg_gravar(q, 'CAMINHO_USUARIOS', cen)
        reg('P03 cadastro novo no central entra na próxima atualização; central ausente = ERRO e a tabela fica',
            r3.startswith('OK|') and tem_novo and r3b.startswith('ERRO|') and fica,
            {'retorno': r3[:40], 'novo_na_tabela': tem_novo, 'ausente': r3b[:90], 'tabela_mantida': fica})

        # ---------------------------------------------------------------- P04
        def login(u, p):
            q.nome('loginUser').Value = u
            q.nome('loginPass').Value = p
            q.run('mSeguranca.DoLogin', teto=600)
            return str(q.nome('currentUser').Value or ''), str(q.nome('currentPapel').Value or ''), \
                str(q.nome('loginMsg').Value or '')
        a = login(TEC, S_TEC)
        b = login(ANA, 'errada#1A')
        c = login(INAT, S_ANA)
        d = login(ANA, S_ANA)
        reg('P04 login pela tabela: TÉCNICO e ANALISTA com o papel do cargo; senha errada e INATIVO não entram',
            a[:2] == (TEC, 'TÉCNICO') and b[0] == '' and c[0] == '' and 'inativo' in c[2].lower() and d[:2] == (ANA, 'ANALISTA'),
            {'tec': a[:2], 'errada': b[2][:60], 'inativo': c[2][:60], 'ana': d[:2]})

        # ---------------------------------------------------------------- P05
        lib = q.ws('Liberação')
        r = next((i for i in range(4, 204) if lib.Cells(i, 2).Value not in (None, '')
                  and all(lib.Cells(i, c).Value in (None, '') for c in range(3, 11))), None)
        if r is None:
            raise RuntimeError('pré-condição: nenhuma corrida sem assinatura na Liberação')
        m5 = al.Cells(al.Rows.Count, 1).End(-4162).Row
        antes = dt.datetime.now() - dt.timedelta(seconds=2)
        s1 = str(q.run('mSeguranca.AssinarCom', lib.Cells(r, 3), TEC, S_TEC, 'INICIADO', teto=300))
        depois = dt.datetime.now() + dt.timedelta(seconds=2)
        dval = lib.Cells(r, 4).Value
        dval = dt.datetime(dval.year, dval.month, dval.day, dval.hour, dval.minute, dval.second) if hasattr(dval, 'year') else None
        ini_ok = (s1 == 'OK' and lib.Cells(r, 3).Value == 'QA Técnico Cento e Treze' and dval and antes <= dval <= depois
                  and rich(lib.Cells(r, 5)) and lib.Cells(r, 9).Value == TEC)
        s2 = str(q.run('mSeguranca.AssinarCom', lib.Cells(r, 6), TEC, S_TEC, 'FINALIZADO', teto=300))
        recusa = s2 != 'OK' and all(lib.Cells(r, c).Value in (None, '') for c in (6, 7, 8, 10))
        s3 = str(q.run('mSeguranca.AssinarCom', lib.Cells(r, 6), ANA, S_ANA, 'FINALIZADO', teto=300))
        fim_ok = (s3 == 'OK' and lib.Cells(r, 6).Value == 'QA Analista Cento e Treze' and hasattr(lib.Cells(r, 7).Value, 'year')
                  and rich(lib.Cells(r, 8)) and lib.Cells(r, 10).Value == ANA)
        acoes5 = [al.Cells(x, 7).Value for x in range(m5 + 1, al.Cells(al.Rows.Count, 1).End(-4162).Row + 1)]
        reg('P05 Liberação: INICIADO (técnico) e FINALIZADO (analista) com nome completo, data e hora e imagem; '
            'FINALIZADO por técnico recusado',
            ini_ok and recusa and fim_ok and 'ASSINATURA_INICIADO' in acoes5 and 'ASSINATURA_FINALIZADO' in acoes5
            and 'ASSINATURA_RECUSADA' in acoes5,
            {'linha': r, 'iniciado': [s1, lib.Cells(r, 3).Value, str(dval), rich(lib.Cells(r, 5))],
             'tecnico_finaliza': s2[:60], 'finalizado': [s3, lib.Cells(r, 6).Value, rich(lib.Cells(r, 8))]})

        # ---------------------------------------------------------------- P06
        q.run('mLotes.AtualizarListaLiberacao', teto=600)
        img_fica = rich(lib.Cells(r, 5)) and rich(lib.Cells(r, 8))
        q.run('mLotes.FlushLoteAtual', teto=600)
        st = q.ws('LiberStore')
        achou = None
        for i in range(2, st.UsedRange.Rows.Count + 2):
            if st.Cells(i, 7).Value == TEC and str(st.Cells(i, 9).Value or '').split('.')[0] == str(lib.Cells(r, 1).Value).split('.')[0]:
                achou = i
                break
        st_ok = achou is not None and st.Cells(achou, 1).Value == 'QA Técnico Cento e Treze' and \
            hasattr(st.Cells(achou, 2).Value, 'year') and st.Cells(achou, 8).Value == ANA and \
            not any(isinstance(st.Cells(achou, c).Value, int) and st.Cells(achou, c).Value < -2000000000 for c in range(1, 9)) \
            and st.Cells(achou, 3).Text != '#VALOR!' and st.Cells(achou, 3).Text != '#VALUE!'
        # troca do lote em uso ida e volta
        lotes = [str(c.Value).strip() for c in wb.Names('regLoteCol').RefersToRange if str(c.Value or '').strip()]
        atual = str(q.nome('loteAtivo').Value).strip()
        outro = next((x for x in lotes if x != atual), None)
        volta = False
        run_r = lib.Cells(r, 1).Value
        if outro:
            xl.EnableEvents = False
            q.nome('loteAtivo').Value = outro
            q.run('mLotes.TrocarLote', teto=900)
            q.nome('loteAtivo').Value = atual
            q.run('mLotes.TrocarLote', teto=900)
            r6 = next((i for i in range(4, 204) if lib.Cells(i, 1).Value == run_r), None)
            volta = r6 is not None and lib.Cells(r6, 3).Value == 'QA Técnico Cento e Treze' and \
                lib.Cells(r6, 6).Value == 'QA Analista Cento e Treze' and rich(lib.Cells(r6, 5)) and rich(lib.Cells(r6, 8))
        reg('P06 imagens ficam ao atualizar a lista; LiberStore guarda nome, data e login; troca de lote ida e volta '
            'devolve nome e imagem', img_fica and st_ok and volta,
            {'imagens_apos_lista': img_fica, 'linha_store': achou, 'store_ok': st_ok, 'outro_lote': bool(outro), 'volta': volta})

        # ---------------------------------------------------------------- P07
        cm = None
        for comp in wb.VBProject.VBComponents:
            try:
                if comp.Type == 100 and comp.Properties('Name').Value == 'Liberação':
                    cm = comp.CodeModule
            except Exception:
                pass
        cod = cm.Lines(1, cm.CountOfLines) if cm else ''
        reg('P07 duplo clique da Liberação: C:E = INICIADO, F:H = FINALIZADO',
            'Target.Column < LIB_INI Or Target.Column > LIB_FIM + 2' in cod and '"FINALIZADO"' in cod and '"INICIADO"' in cod,
            {'modulo': bool(cm)})
    except Exception as e:                           # noqa: BLE001
        reg('Z99 Execucao da suite sem excecao', False, {'erro': repr(e), 'trace': traceback.format_exc()[-1500:]})
    finally:
        q.fechar(salvar=False)
        shutil.rmtree(pasta, ignore_errors=True)
    h1 = sha256_arquivo(caminho)
    reg('Y00 Seguranca do teste: arquivo de entrada intacto (SHA-256 igual antes e depois)', h0 == h1, {})
    if saida:
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [x for x in RES if x['resultado'] == 'FAIL']
    print(f'\n=== {produto} ADR-113: {len(RES) - len(falhas)} PASS / {len(falhas)} FAIL ===', flush=True)
    return falhas


if __name__ == '__main__':
    a = sys.argv[1:]
    c = a[a.index('--central') + 1] if '--central' in a else None
    falhas = executar(a[0], os.path.abspath(a[1]), a[2] if len(a) > 2 else None, c)
    sys.exit(1 if falhas else 0)
