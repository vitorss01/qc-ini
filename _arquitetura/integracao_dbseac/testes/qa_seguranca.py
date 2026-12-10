# -*- coding: utf-8 -*-
"""QA de SEGURANCA (ADR-059 + QUALITY_GATE 3.3/3.5) -- roda numa COPIA ja instalada e blindada.

Uso: python qa_seguranca.py <Bioquimica|Hematologia> <copia.xlsm> [saida.json]

Exercita o caminho real: a aba Login (loginUser/loginPass + DoLogin), a tabela Profissionais Registrados
(ADR-113: o unico cadastro; sem cadastro local), Logout e o nucleo
do Modo Desenvolvedor. Os usuarios de teste (QA_*) sao criados so nesta copia, com hash
calculado aqui (SHA-256 da senha ASCII, o mesmo que o SHA256Hex do VBA). Nada e salvo.

A pergunta de cada teste e a do achado CRITICO da FASE3A: alguem consegue se promover,
assumir a identidade de outro ou agir sem deixar rastro?
"""
import os as _o_sa, sys as _s_sa; _s_sa.path.insert(0, _o_sa.path.dirname(_o_sa.path.dirname(_o_sa.path.abspath(__file__))) if _o_sa.path.basename(_o_sa.path.dirname(_o_sa.path.abspath(__file__))) == 'testes' else _o_sa.path.dirname(_o_sa.path.abspath(__file__))); from senha_abas import SENHA as _SENHA_ABAS  # noqa: E402,E401 (ADR-108)
import hashlib
import json
import os
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
sys.path.insert(0, os.path.join(AQUI, '..'))
sys.path.insert(0, os.path.join(AQUI, '..', '..', 'etapa1_multilote'))
import xlh  # noqa: E402
import blindar_entrega  # noqa: E402

RES = []
SENHA_PROT = _SENHA_ABAS
SENHAS = {'QA_ADM': 'QaAdm#2026x', 'QA_ANA': 'QaAna#2026y', 'QA_TEC': 'QaTec#2026z'}
NOVAS = {'QA_TEC2': 'QaTec2#2026w', 'QA_ANA_NOVA': 'QaAnaNova#2026v', 'QA_ADM_RESET': 'QaReset#2026u',
         'QA_ADM_PROPRIA': 'QaAdmPropria#2026t', 'QA_FORJA': 'QaForja#2026s'}


def reg(teste, ok, evid):
    RES.append({'teste': teste, 'resultado': 'PASS' if ok else 'FAIL', 'evidencia': evid})
    print(('PASS ' if ok else 'FAIL ') + teste + ' -- ' + json.dumps(evid, ensure_ascii=False, default=str)[:500], flush=True)


def pbkdf2_qa(t, it=1000):
    """hash no formato do mSenha (iteracoes baixas: so para o QA; o VBA le as iteracoes do proprio hash)"""
    import os as _os
    s = _os.urandom(16)
    return f'pbkdf2_sha256${it}${s.hex()}${hashlib.pbkdf2_hmac("sha256", t.encode("utf-8"), s, it).hex()}'


def sha(t):
    return hashlib.sha256(t.encode('latin-1')).hexdigest()


def confere(senha, h):
    """ADR-084: a senha bate com o hash gravado -- SHA-256 antigo (o teste o grava) ou PBKDF2 (o login certo migra o
    antigo; o cadastro do ADM ja grava PBKDF2)."""
    h = str(h or '').strip()
    p = h.split('$')
    if len(p) == 4 and p[0] == 'pbkdf2_sha256':
        return hashlib.pbkdf2_hmac('sha256', senha.encode('utf-8'), bytes.fromhex(p[2]), int(p[1])).hex() == p[3]
    return h.lower() == sha(senha)



def mesmas_senhas(h0, h1):
    """Nenhuma senha mudou entre as duas fotos da coluna de hash. ADR-084: o login certo de um usuario com o SHA-256
    antigo regrava o hash em PBKDF2 (mesma senha) -- isso nao e troca de senha."""
    conhecidas = list(SENHAS.values()) + list(NOVAS.values())
    for i in set(h0) | set(h1):
        a, b = h0.get(i, ''), h1.get(i, '')
        if a == b:
            continue
        if not any(a == sha(x) and confere(x, b) for x in conhecidas):
            return False
    return True


ABA_PROF, TAB_PROF = 'Profissionais Registrados', 'tblProfissionais'     # ADR-113: o unico cadastro (do arquivo central)
CARGO = {'ADM': 'ADMIN', 'ANALISTA': 'Analista de Laboratório', 'TÉCNICO': 'Técnico de Laboratório'}


class Seg:
    def __init__(self, caminho):
        self.ex = xlh.Excel()
        self.wb = self.ex.abrir(caminho)
        self.us = self.wb.Worksheets(ABA_PROF)
        self.lo = self.us.ListObjects(TAB_PROF)

    def add_prof(self, login, papel, senha, situacao='ATIVO'):
        """Profissional de TESTE na tblProfissionais desta copia (como se viesse do central; o hash SHA-256 antigo
        tambem e aceito pela conferencia -- PBKDF2 e conferido no qa_usuarios/qa_adr113)."""
        self.us.Unprotect(SENHA_PROT)
        lr = self.lo.ListRows.Add()
        lr.Range.Value = (('QA ' + papel, login, CARGO[papel], pbkdf2_qa(senha), None, '', situacao),)

    def run(self, macro, *a):
        return self.ex.run("'" + self.wb.Name + "'!" + macro, *a, teto=300)

    def nome(self, n):
        return self.wb.Names(n).RefersToRange

    def val(self, n):
        v = self.nome(n).Value
        return '' if v is None else str(v)

    def hashes(self):
        v = self.lo.DataBodyRange.Value
        return {str(r[1]): str(r[3] or '').lower() for r in v}

    def login(self, u, p):
        self.nome('loginUser').Value = u
        self.nome('loginPass').Value = p
        self.run('mSeguranca.DoLogin')
        return self.val('currentUser'), self.val('currentPapel'), self.val('loginMsg')

    def cadastrar(self, login, senha, papel='', nome_='QA'):
        self.nome('cadLogin').Value = login
        self.nome('cadNome').Value = nome_
        self.nome('cadSenha').Value = senha
        self.nome('cadPapel').Value = papel
        self.run('mSeguranca.CadastrarUsuario')
        return self.val('cadMsg')

    def log_linhas(self):
        al = self.wb.Worksheets('Audit_Log')
        ult = al.Cells(al.Rows.Count, 1).End(-4162).Row
        return ult

    def eventos(self, desde):
        al = self.wb.Worksheets('Audit_Log')
        ate = self.log_linhas()
        out = []
        for r in range(desde + 1, ate + 1):
            out.append({'acao': al.Cells(r, 7).Value, 'categoria': al.Cells(r, 6).Value, 'usuario': al.Cells(r, 25).Value,
                        'papel_sessao': al.Cells(r, 26).Value, 'st_ant': al.Cells(r, 21).Value, 'st_novo': al.Cells(r, 22).Value,
                        'parecer': al.Cells(r, 24).Value})
        return out

    def texto_log(self, desde):
        al = self.wb.Worksheets('Audit_Log')
        ate = self.log_linhas()
        v = al.Range(al.Cells(desde + 1, 1), al.Cells(ate, 33)).Value
        if not isinstance(v, tuple):
            v = ((v,),)
        return ' '.join(str(c) for linha in v for c in linha if c is not None)

    def fechar(self):
        self.ex.fechar(salvar=False)


def executar(produto, caminho, saida):
    # ------------------------------------------------------------ S01: o arquivo SALVO, lido como zip
    reg('S01 Arquivo salvo travado (XML): só Login visível, toda aba com <sheetProtection>, estrutura travada',
        blindar_entrega.verificar(caminho), {'arquivo': os.path.basename(caminho)})

    q = Seg(caminho)
    try:
        us = q.us
        # ------------------------------------------------------------ S02: aba Profissionais Registrados (ADR-113)
        nomes = [n.Name for n in q.wb.Names]
        destravadas = 0
        for c in us.UsedRange.Cells:
            if not c.Locked:
                destravadas += 1
        sess_cel = [str(q.wb.Names(n).RefersTo) for n in ('currentUser', 'currentPapel')]
        reg('S02 Profissionais Registrados: aba protegida, nenhuma célula editável, hash oculto, sem área de cadastro local '
            '(cad*); sessão fora dela e vazia no arquivo',
            bool(us.ProtectContents) and destravadas == 0 and us.Columns(4).Hidden
            and not any(n.startswith('cad') for n in nomes) and all('Cfg_Integracao' in x for x in sess_cel)
            and q.val('currentUser') == '' and q.val('currentPapel') == '',
            {'protegida': bool(us.ProtectContents), 'celulas_editaveis': destravadas, 'hash_oculto': us.Columns(4).Hidden,
             'sessao_em': sess_cel, 'sessao': [q.val('currentUser'), q.val('currentPapel')]})

        # ------------------------------------------------------------ preparo: profissionais QA_* (so nesta copia)
        try:
            q.wb.Unprotect(SENHA_PROT)
        except Exception:
            pass
        for lg, pp in (('QA_ADM', 'ADM'), ('QA_ANA', 'ANALISTA'), ('QA_TEC', 'TÉCNICO')):
            q.add_prof(lg, pp, SENHAS[lg])
        q.add_prof('QA_INATIVO', 'ANALISTA', SENHAS['QA_ANA'], 'INATIVO')
        q.run('mSeguranca.LockApp')        # o mesmo que Workbook_Open: tela de login, tudo protegido
        marca0 = q.log_linhas()

        # ------------------------------------------------------------ S03: login falho
        u, p, msg = q.login('QA_ANA', 'senha-errada')
        ev = [e for e in q.eventos(marca0) if e['acao'] == 'LOGIN_FALHOU']
        reg('S03 Senha errada: não entra, sessão vazia, LOGIN_FALHOU na trilha (com o login tentado, sem a senha)',
            u == '' and p == '' and 'invalidos' in msg and ev and 'QA_ANA' in str(ev[-1]['parecer']),
            {'sessao': [u, p], 'msg': msg, 'evento': ev[-1:] if ev else None})

        # ------------------------------------------------------------ S04: login ANALISTA
        m = q.log_linhas()
        u, p, msg = q.login('QA_ANA', SENHAS['QA_ANA'])
        ev = [e for e in q.eventos(m) if e['acao'] == 'LOGIN']
        calc_oculto = q.wb.Worksheets('Calc').Visible == 2
        audit_filtra = q.wb.Worksheets('Audit_Log').Protection.AllowFiltering
        reg('S04 Login ANALISTA: sessão = tabela (QA_ANA/ANALISTA), LOGIN na trilha, Calc oculta, Audit_Log filtrável',
            u == 'QA_ANA' and p == 'ANALISTA' and ev and ev[-1]['usuario'] == 'QA_ANA' and calc_oculto and audit_filtra,
            {'sessao': [u, p], 'evento': ev[-1:] if ev else None, 'calc_veryHidden': calc_oculto,
             'audit_AllowFiltering': audit_filtra})

        # ------------------------------------------------------------ S05..S09: sem cadastro no QC (ADR-113)
        hashes0 = q.hashes()
        q.run('mSeguranca.UnprotectAll')                 # Alt+F8 de um ANALISTA
        ainda5 = bool(us.ProtectContents) and bool(q.wb.Worksheets('Configuração').ProtectContents)
        u_ini, p_ini, msg_ini = q.login('QCINI', 'qualquer')           # o usuario local antigo nao existe mais
        u_in, p_in, msg_in = q.login('QA_INATIVO', SENHAS['QA_ANA'])
        q.login('QA_ANA', SENHAS['QA_ANA'])
        reg('S05 ANALISTA: UnprotectAll (Alt+F8) não desprotege nada; a tabela de profissionais continua protegida',
            ainda5, {'abas_continuam_protegidas': ainda5})
        reg('S06 Usuário local antigo (QCINI) não entra: o único cadastro é o central', u_ini == '' and p_ini == '',
            {'sessao': [u_ini, p_ini], 'msg': msg_ini})
        reg('S07 Profissional INATIVO no cadastro: não entra (mensagem de inativo)',
            u_in == '' and p_in == '' and 'inativo' in msg_in.lower(), {'msg': msg_in})
        reg('S08 Nenhuma senha muda no QC: o cadastro e a troca de senha só existem no arquivo central',
            q.hashes() == hashes0 and not any(n.Name.startswith('cad') for n in q.wb.Names), {})
        hashes1 = q.hashes()

        # ------------------------------------------------------------ S10: sessao forjada (celula e login da sessao)
        cfg = q.wb.Worksheets('Cfg_Integracao')
        bloqueado = q.nome('currentPapel').Locked is True and bool(cfg.ProtectContents)
        # defesa em profundidade 1: papel forcado na celula -> o papel vem da tabela
        cfg.Unprotect(SENHA_PROT)
        q.nome('currentPapel').Value = 'ADM'
        q.run('mSeguranca.ReprotectAll')
        q.run('mSeguranca.UnprotectAll')
        a10 = bool(q.wb.Worksheets('Configuração').ProtectContents)
        # defesa em profundidade 2: LOGIN da sessao forcado para o ADM -> a ancora em memoria e do DoLogin
        cfg.Unprotect(SENHA_PROT)
        q.nome('currentUser').Value = 'QA_ADM'
        q.nome('currentPapel').Value = 'ADM'
        q.run('mSeguranca.ReprotectAll')
        q.run('mSeguranca.UnprotectAll')
        b10 = bool(q.wb.Worksheets('Configuração').ProtectContents)
        reg('S10 Sessão forjada: célula travada; papel forçado → papel vem da tabela; login forçado para o ADM → a âncora '
            'em memória recusa; nada é desprotegido',
            bloqueado and a10 and b10, {'celula_bloqueada': bloqueado, 'papel_forcado_continua_protegido': a10,
                                        'login_forcado_continua_protegido': b10})

        # ------------------------------------------------------------ S11/S12: logout, TECNICO e Alt+F8
        m = q.log_linhas()
        q.run('mSeguranca.Logout')
        sess = [q.val('currentUser'), q.val('currentPapel')]
        ev = [e for e in q.eventos(m) if e['acao'] == 'LOGOUT']
        # sem login, UnlockApp pela lista de macros (Alt+F8) nao revela nada
        q.run('mSeguranca.UnlockApp')
        visiveis = [ws.Name for ws in q.wb.Worksheets if ws.Visible == -1]
        reg('S11 Logout limpa a sessão (LOGOUT na trilha); UnlockApp sem login (Alt+F8) não revela nenhuma aba',
            sess == ['', ''] and ev and visiveis == ['Login'], {'sessao': sess, 'visiveis_apos_UnlockApp': visiveis})
        u12, p12, _ = q.login('QA_TEC', SENHAS['QA_TEC'])
        q.run('mSeguranca.UnprotectAll')                 # Alt+F8 de um TECNICO
        ainda = bool(us.ProtectContents) and bool(q.wb.Worksheets('Configuração').ProtectContents)
        reg('S12 TÉCNICO: entra como TÉCNICO; UnprotectAll (Alt+F8) não desprotege nada; nenhum hash mudou',
            p12 == 'TÉCNICO' and ainda and q.hashes() == hashes1,
            {'sessao': [u12, p12], 'abas_continuam_protegidas': ainda})
        q.run('mSeguranca.Logout')

        # ------------------------------------------------------------ S13/S14: ADM e login repetido
        u, p, _ = q.login('QA_ADM', SENHAS['QA_ADM'])
        q.run('mSeguranca.UnprotectAll')
        aberto = not q.wb.Worksheets('Configuração').ProtectContents
        reg('S13 Cargo ADMIN do cadastro = papel ADM: entra e desprotege as abas técnicas',
            u == 'QA_ADM' and p == 'ADM' and aberto, {'sessao': [u, p], 'configuracao_desprotegida': aberto})
        q.run('mSeguranca.Logout')
        q.add_prof('qa_ana', 'ADM', 'Outra#2026q')                    # mesmo login (outra caixa) com papel maior
        u14, p14, msg14 = q.login('QA_ANA', SENHAS['QA_ANA'])
        u14b, p14b, _ = q.login('qa_ana', 'Outra#2026q')
        reg('S14 Login repetido na tabela (outra caixa): nenhum dos dois entra -- ninguém ganha papel por homônimo',
            u14 == '' and u14b == '', {'msg': msg14, 'sessoes': [u14, p14, u14b, p14b]})

        # ------------------------------------------------------------ S15: Modo Desenvolvedor
        m = q.log_linhas()
        r15 = q.run('mSeguranca.AtivarModoDesenvolvedor', 'nao-e-a-senha')
        ev = [e for e in q.eventos(m) if e['acao'] == 'MODO_DESENVOLVEDOR_RECUSADO']
        reg('S15 Modo Desenvolvedor com senha errada: não abre e deixa marca na trilha',
            r15 is False and bool(ev),
            {'retorno': r15, 'evento': ev[-1:] if ev else None})

        # ------------------------------------------------------------ S16/S17: trilha
        txt = q.texto_log(marca0)
        vazou = [s for s in list(SENHAS.values()) + list(NOVAS.values()) if s in txt or sha(s) in txt.lower()]
        seg = [e['categoria'] for e in q.eventos(marca0)]
        reg('S16 Nenhuma senha nem hash de senha na trilha; todos os eventos de acesso na categoria SEGURANCA',
            not vazou and seg and all(c == 'SEGURANCA' for c in seg), {'vazamentos': vazou, 'eventos': len(seg)})
        integ = str(q.run('mAuditoria.VerificarIntegridadeLog'))
        reg('S17 Cadeia de hash da Audit_Log íntegra depois de todos os eventos de segurança', integ.startswith('OK|'),
            {'verificacao': integ})
    finally:
        q.fechar()
    gravar_em_sessao(caminho)
    if saida:
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [r for r in RES if r['resultado'] == 'FAIL']
    print(f'\n=== {produto} segurança: {len(RES) - len(falhas)} PASS / {len(falhas)} FAIL ===', flush=True)
    return falhas


def gravar_em_sessao(caminho):
    """S18-S20 (auditoria 04/10/2026): Ctrl+S no meio de uma sessao ADM. Numa copia DESCARTAVEL -- o arquivo
    testado nao e regravado (a bateria roda sobre os bytes que vao para a producao)."""
    import shutil
    import tempfile
    pasta = tempfile.mkdtemp(prefix='qa_grava_')
    tmp = os.path.join(pasta, os.path.basename(caminho))
    shutil.copy2(caminho, tmp)
    q = Seg(tmp)
    try:
        try:
            q.wb.Unprotect(SENHA_PROT)
        except Exception:
            pass
        q.add_prof('QA_ADM', 'ADM', SENHAS['QA_ADM'])
        q.run('mSeguranca.LockApp')
        sess0 = q.run('mSeguranca.SessaoAtiva')
        u, p, _ = q.login('QA_ADM', SENHAS['QA_ADM'])
        sess1 = q.run('mSeguranca.SessaoAtiva')
        audit_prot = bool(q.wb.Worksheets('Audit_Log').ProtectContents)
        cfg_aberta = not q.wb.Worksheets('Configuração').ProtectContents
        reg('S18 Sessão ADM: abas técnicas desprotegidas, mas a trilha (Audit_Log) continua protegida -- antes o ADM a '
            'editava sem rastro; SessaoAtiva (guarda das macros que alteram dados, ex.: NovoLote) só depois do login',
            p == 'ADM' and audit_prot and cfg_aberta and sess0 is False and sess1 is True,
            {'papel': p, 'audit_protegida': audit_prot, 'configuracao_aberta': cfg_aberta,
             'sessao_antes_depois_login': [sess0, sess1]})
        q.wb.Worksheets('Painel').Activate()
        q.ex.xl.EnableEvents = True                  # o Ctrl+S do usuario: BeforeSave/AfterSave rodam
        q.wb.Save()
        q.ex.xl.EnableEvents = False
        vis = [ws.Name for ws in q.wb.Worksheets if ws.Visible == -1]
        ativa = q.wb.ActiveSheet.Name
        sess2 = q.run('mSeguranca.SessaoAtiva')
        reg('S19 Depois do Ctrl+S a sessão continua como estava: mesma aba ativa, abas do ADM visíveis e abertas, '
            'sessão válida, pasta marcada como salva',
            q.val('currentUser') == 'QA_ADM' and 'Painel' in vis and 'Login' not in vis and ativa == 'Painel'
            and bool(q.wb.Saved) and sess2 is True and not q.wb.Worksheets('Configuração').ProtectContents,
            {'aba_ativa': ativa, 'visiveis': len(vis), 'sessao': q.val('currentUser'), 'saved': q.wb.Saved,
             'sessao_ativa': sess2})
    finally:
        q.fechar()
    trav = blindar_entrega.verificar(tmp)
    r = Seg(tmp)                                     # sem eventos: o Workbook_Open nao limpa nada
    try:
        gravado = [r.val('currentUser'), r.val('currentPapel')]
    finally:
        r.fechar()
    shutil.rmtree(pasta, ignore_errors=True)
    reg('S20 O arquivo gravado NO MEIO da sessão ADM está TRAVADO no disco (XML: só Login visível, toda aba com '
        '<sheetProtection>, estrutura travada) e sem a identidade da sessão -- com macros desabilitadas não abre nada',
        trav and gravado == ['', ''], {'xml_travado': trav, 'sessao_gravada': gravado})


if __name__ == '__main__':
    falhas = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if falhas else 0)
