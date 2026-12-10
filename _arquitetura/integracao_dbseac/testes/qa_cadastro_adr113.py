# -*- coding: utf-8 -*-
"""QA do ADR-113 (arquivo central) -- o ADMIN libera a redefinicao de senha; cada profissional redefine a propria
senha sem a antiga. Roda numa COPIA do QC_INI_cadastrar usuarios.xlsm ja instalada (instalar_cadastro_central.py),
com senhas de TESTE. Nenhum login real e impresso (so contagens).

Uso: python qa_cadastro_adr113.py <copia_central_instalada.xlsm> <saida.json>

  C01 VBA compilado; botoes LIBERAR / REDEFINIR / BLOQUEAR com a macro certa; aba do cadastro sem protecao (a imagem da
      assinatura e colada a mao na coluna E)
  C02 bloqueado: redefinir e recusado e nada e gravado
  C03 primeiro acesso: ADMIN sem confirmar recusado; com senha fraca recusado; com senha + confirmacao: OK|PRIMEIRO,
      hash pbkdf2 que o hashlib confere; liberado
  C04 liberado: profissional redefine sem a senha antiga (hash confere); recusas: senhas diferentes, fraca, login
      inexistente, linha ADMIN, login INATIVO
  C05 BLOQUEAR: redefinir volta a ser recusado
  C06 desbloquear de novo: senha errada recusada; nao-ADMIN recusado; senha certa OK (sem PRIMEIRO); primeiro acesso nao
      vale mais para outro ADMIN sem senha
  C07 as imagens da coluna ASSINATURA continuam (mesma contagem); LOG_CADASTRO sem nenhuma senha de teste
"""
import hashlib
import json
import os
import sys
import time
import traceback

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(AQUI, '..', '..', 'etapa1_multilote'))
sys.path.insert(0, os.path.join(AQUI, '..'))
import xlh
import senha_abas  # noqa: E402

SENHA_ADM = 'QaAdmin#2113x'
SENHA_NOVA = 'QaNova#2113y'
RES = []


def reg(caso, ok, det=''):
    RES.append({'caso': caso, 'ok': bool(ok), 'detalhe': str(det)[:400]})
    print(('PASS ' if ok else 'FAIL ') + caso + (' | ' + str(det)[:200] if det else ''), flush=True)


def pbkdf2_ok(senha, h):
    p = str(h).split('$')
    return (len(p) == 4 and p[0] == 'pbkdf2_sha256' and
            hashlib.pbkdf2_hmac('sha256', senha.encode('utf-8'), bytes.fromhex(p[2]), int(p[1])).hex() == p[3])


def abas_protegidas_no_disco(arq):
    """{nome da aba: tem <sheetProtection>} lendo o xlsm (zip) -- copia antes, o Excel segura o arquivo."""
    import re
    import shutil
    import tempfile
    import zipfile
    tmp = os.path.join(tempfile.mkdtemp(prefix='qa113c_'), 'c.zip')
    shutil.copy2(arq, tmp)
    with zipfile.ZipFile(tmp) as z:
        wbx = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        alvo = dict(re.findall(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
        alvo.update({k: v for v, k in re.findall(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
        out = {}
        for nome, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx):
            t = alvo.get(rid, '').lstrip('/')
            t = t if t.startswith('xl/') else 'xl/' + t
            out[nome] = '<sheetProtection' in z.read(t).decode('utf-8')
    return out


def main(caminho, saida):
    ex = xlh.Excel()
    print('EXCEL_PID', ex.pid, flush=True)
    try:
        wb = ex.abrir(os.path.abspath(caminho))
        nm = wb.Name
        ws = wb.Worksheets('REGISTRO_DE_USUÁRIOS')
        lo = ws.ListObjects('tb_registro_usuários')

        def run(m, *a):
            return str(ex.run(f"'{nm}'!{m}", *a))

        def linhas():
            v = lo.DataBodyRange.Value
            return [[('' if x is None else str(x)) for x in r] for r in v]

        def rich_count():
            n = 0
            for i in range(1, lo.ListRows.Count + 1):
                try:
                    n += 1 if lo.DataBodyRange.Cells(i, 5).HasRichDataType else 0
                except Exception:
                    pass
            return n
        img0 = rich_count()
        L = linhas()
        adm = [r for r in L if r[2].strip().upper() == 'ADMIN']
        outros = [r for r in L if r[2].strip().upper() != 'ADMIN' and r[6].strip().upper() != 'INATIVO']
        if not adm or not outros:
            raise SystemExit('copia sem linha ADMIN ou sem profissional ativo')
        # estado de partida do teste: ninguem com senha (o primeiro acesso precisa disto)
        senha_ok = None
        for sx in senha_abas.SENHAS_ACEITAS:              # a copia instalada vem protegida (ADR-113)
            try:
                ws.Unprotect(sx)
                senha_ok = sx
                break
            except Exception:
                pass
        lo.ListColumns(4).DataBodyRange.Value = tuple(('',) for _ in L)
        run('mCadastro.ProtegerCadastro')
        adm_login, alvo = adm[0][1], outros[0][1]
        nomes = [s.Name for s in ws.Shapes]
        macros = {s.Name: s.OnAction for s in ws.Shapes}
        ok1 = (all(b in nomes for b in ('btnLiberarRedef', 'btnRedefinir', 'btnBloquearRedef')) and
               'AbrirDesbloqueio' in macros['btnLiberarRedef'] and 'AbrirRedefinir' in macros['btnRedefinir'] and
               'BloquearRedefinicao' in macros['btnBloquearRedef'])
        reg('C01 botoes LIBERAR/REDEFINIR/BLOQUEAR', ok1, str(macros)[:120])
        # ADR-113: sem ADMIN, abas protegidas; cargo nao se edita a mao; a coluna E (ASSINATURA) aceita a imagem
        lg_ws = wb.Worksheets('LOG_CADASTRO')
        try:
            lo.DataBodyRange.Cells(1, 3).Value = 'ADMIN_FORJADO'
            editou = True
        except Exception:
            editou = False
        com_img = [i for i in range(1, lo.ListRows.Count + 1) if lo.DataBodyRange.Cells(i, 5).HasRichDataType]
        sem_img = [i for i in range(1, lo.ListRows.Count + 1) if not lo.DataBodyRange.Cells(i, 5).HasRichDataType]
        colou = None
        if com_img:
            # destino: uma linha sem imagem, ou a celula da coluna E logo abaixo da tabela (todas com imagem)
            dest = lo.DataBodyRange.Cells(sem_img[-1], 5) if sem_img else lo.DataBodyRange.Cells(lo.ListRows.Count + 2, 5)
            lo.DataBodyRange.Cells(com_img[0], 5).Copy(dest)
            colou = bool(dest.HasRichDataType)
            dest.ClearContents()
        reg('C01b protegido sem ADMIN: cargo nao editavel a mao, LOG protegido, imagem cola na coluna E',
            ws.ProtectContents and lg_ws.ProtectContents and not editou and ws.Range('E5').Locked is False
            and colou is True and senha_ok is not None,
            f'protegida={ws.ProtectContents} log={lg_ws.ProtectContents} editou={editou} colou={colou}')

        r2 = run('mCadastro.RedefinirSenhaLiberada', alvo, SENHA_NOVA, SENHA_NOVA)
        h2 = [r for r in linhas() if r[1] == alvo][0][3]
        reg('C02 bloqueado: redefinir recusado, nada gravado', r2.startswith('ERRO|Função bloqueada') and h2 == '', r2[:80])

        a = run('mCadastro.DesbloquearAdm', adm_login, SENHA_ADM, '')
        b = run('mCadastro.DesbloquearAdm', adm_login, 'fraca', 'fraca')
        c = run('mCadastro.DesbloquearAdm', adm_login, SENHA_ADM, SENHA_ADM)
        hadm = [r for r in linhas() if r[1] == adm_login][0][3]
        lib = run('mCadastro.RedefinicaoLiberada')
        reg('C03 primeiro acesso: sem confirmar e fraca recusados; com confirmacao OK|PRIMEIRO e hash confere',
            a.startswith('ERRO|Primeiro acesso') and b.startswith('ERRO|') and c.startswith('OK|PRIMEIRO|') and
            pbkdf2_ok(SENHA_ADM, hadm) and lib == 'True', f'{a[:30]} / {b[:30]} / {c[:12]} / liberada={lib}')
        reg('C03b ADMIN logado: aba do cadastro livre; LOG continua protegido',
            (not ws.ProtectContents) and lg_ws.ProtectContents, f'{ws.ProtectContents} / {lg_ws.ProtectContents}')

        d = run('mCadastro.RedefinirSenhaLiberada', alvo, SENHA_NOVA, SENHA_NOVA)
        h4 = [r for r in linhas() if r[1] == alvo][0][3]
        rec = [run('mCadastro.RedefinirSenhaLiberada', alvo, SENHA_NOVA, SENHA_NOVA + 'z'),
               run('mCadastro.RedefinirSenhaLiberada', alvo, 'curta1', 'curta1'),
               run('mCadastro.RedefinirSenhaLiberada', 'qa_nao_existe_113', SENHA_NOVA, SENHA_NOVA),
               run('mCadastro.RedefinirSenhaLiberada', adm_login, SENHA_NOVA, SENHA_NOVA)]
        # INATIVO: marca um profissional de teste como INATIVO so nesta copia
        i_in = [i for i, r in enumerate(linhas(), 1) if r[1] == alvo][0]
        sit0 = lo.DataBodyRange.Cells(i_in, 7).Value
        lo.DataBodyRange.Cells(i_in, 7).Value = 'INATIVO'
        rec.append(run('mCadastro.RedefinirSenhaLiberada', alvo, SENHA_NOVA, SENHA_NOVA))
        lo.DataBodyRange.Cells(i_in, 7).Value = sit0
        h4b = [r for r in linhas() if r[1] == alvo][0][3]
        reg('C04 liberado: senha nova sem a antiga (hash confere); 5 recusas sem gravar',
            d.startswith('OK|') and pbkdf2_ok(SENHA_NOVA, h4) and all(x.startswith('ERRO|') for x in rec) and h4b == h4,
            ' / '.join(x[:40] for x in rec))

        run('mCadastro.Bloquear')
        e = run('mCadastro.RedefinirSenhaLiberada', alvo, SENHA_NOVA + '1', SENHA_NOVA + '1')
        reg('C05 BLOQUEAR: redefinir recusado de novo', e.startswith('ERRO|Função bloqueada') and
            run('mCadastro.RedefinicaoLiberada') == 'False' and ws.ProtectContents, f'{e[:60]} / protegida={ws.ProtectContents}')

        f1 = run('mCadastro.DesbloquearAdm', adm_login, SENHA_ADM + 'x', '')
        f2 = run('mCadastro.DesbloquearAdm', alvo, SENHA_NOVA, '')
        f3 = run('mCadastro.DesbloquearAdm', adm_login, SENHA_ADM, '')
        reg('C06 desbloquear: senha errada e nao-ADMIN recusados; senha certa OK sem PRIMEIRO',
            f1.startswith('ERRO|') and f2.startswith('ERRO|') and f3 == 'OK|' + adm_login, f'{f1[:30]} / {f2[:40]} / {f3[:3]}')
        # C08: Ctrl+B com o ADMIN logado (eventos ligados, como o usuario): no disco a aba vai protegida; na tela segue livre
        ex.xl.EnableEvents = True
        try:
            wb.Save()
        finally:
            ex.xl.EnableEvents = False
        prot_disco = abas_protegidas_no_disco(os.path.abspath(caminho))
        reg('C08 salvar a mao com o ADMIN logado: no disco REGISTRO e LOG protegidos; na tela a aba segue livre',
            prot_disco.get('REGISTRO_DE_USUÁRIOS') and prot_disco.get('LOG_CADASTRO') and not ws.ProtectContents,
            f'disco={prot_disco} tela={ws.ProtectContents}')
        run('mCadastro.Bloquear')

        lg = wb.Worksheets('LOG_CADASTRO').UsedRange.Value
        txt = ' '.join(str(x) for r in lg for x in r if x is not None)
        img1 = rich_count()
        reg('C07 imagens da coluna ASSINATURA intactas; LOG_CADASTRO sem senha',
            img1 == img0 and all(s not in txt for s in (SENHA_ADM, SENHA_NOVA, 'curta1', 'fraca')) and
            'SENHA_REDEFINIDA_PELO_PROFISSIONAL' in txt and 'REDEFINICAO_LIBERADA' in txt, f'imagens {img0}->{img1}')
    except Exception:
        reg('EXCECAO', False, traceback.format_exc()[-400:])
    finally:
        ex.fechar(salvar=False)
        json.dump(RES, open(saida, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        nf = sum(1 for r in RES if not r['ok'])
        print(f'RESUMO {len(RES) - nf} PASS / {nf} FAIL', flush=True)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
