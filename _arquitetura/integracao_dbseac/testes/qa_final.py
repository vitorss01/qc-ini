# -*- coding: utf-8 -*-
"""QA FINAL da nova arquitetura (ADR-057) -- roda numa COPIA ja instalada.

Uso: python qa_final.py <Bioquimica|Hematologia> <copia_instalada.xlsm> [saida.json]

Exercita o sistema PELO CAMINHO REAL: escreve nas tabelas de entrada com os
eventos ligados (o Worksheet_Change carimba), roda mIntegracao.AtualizarDadosCore
(o mesmo nucleo do botao ATUALIZAR DADOS) e confere tblCQ_Final, Eng_Saida
(o que o Levey-Jennings plota), Calc, Estatistica, QA e Audit_Log.

Cada teste devolve PASS/FAIL com a evidencia. Nada e salvo no arquivo, exceto
no teste de fechar/reabrir (que trabalha numa copia propria).
"""
import os as _o_sa, sys as _s_sa; _s_sa.path.insert(0, _o_sa.path.dirname(_o_sa.path.dirname(_o_sa.path.abspath(__file__))) if _o_sa.path.basename(_o_sa.path.dirname(_o_sa.path.abspath(__file__))) == 'testes' else _o_sa.path.dirname(_o_sa.path.abspath(__file__))); from senha_abas import SENHA as _SENHA_ABAS  # noqa: E402,E401 (ADR-108)
import collections
import hashlib
import json
import math
import os
import shutil
import sys
import threading
import time
import traceback
import unicodedata

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(AQUI, '..'))
sys.path.insert(0, os.path.join(AQUI, '..', '..', 'etapa1_multilote'))
import xlh  # noqa: E402
import pqlib  # noqa: E402

RES = []
NAO = 'NÃO'


def reg(teste, ok, evid):
    RES.append({'teste': teste, 'resultado': 'PASS' if ok else 'FAIL', 'evidencia': evid})
    print(('PASS ' if ok else 'FAIL ') + teste + ' -- ' + json.dumps(evid, ensure_ascii=False, default=str)[:600], flush=True)


class QA:
    def __init__(self, produto, caminho):
        self.produto, self.caminho = produto, caminho
        self.bio = produto.startswith('Bio')
        self.nlv = 2 if self.bio else 3
        try:
            self.abrir()
        except Exception:
            # nunca deixa Excel orfao segurando a copia (o proximo teste nao abriria o arquivo)
            if getattr(self, 'ex', None) is not None:
                self.ex.fechar()
            raise

    # ------------------------------------------------------------ infraestrutura
    def abrir(self):
        self.ex = xlh.Excel()
        print('EXCEL_PID', self.ex.pid, flush=True)
        self.wb = self.ex.abrir(self.caminho)
        # o arquivo entregue e salvo BLINDADO (blindar_entrega.py: so Login visivel,
        # estrutura travada); em uso, o login revela as abas. O QA testa o sistema
        # nesse estado revelado -- e como o usuario o encontra -- e nunca salva.
        # Conferido, nao presumido: em 03/10/2026 um Unprotect calado deixou a estrutura
        # travada e a suite caiu em "nao e possivel definir Visible" sem dizer por que.
        erro = None
        for _ in range(6):
            try:
                self.wb.Unprotect(_SENHA_ABAS)
            except Exception as e:
                erro = e
            if not self.wb.ProtectStructure:
                break
            time.sleep(1)
        else:
            raise RuntimeError(f'estrutura continua travada depois de 6 tentativas de Unprotect: {erro}')
        for ws in self.wb.Worksheets:
            for tentativa in range(4):
                try:
                    if ws.Visible != -1:
                        ws.Visible = -1
                    break
                except Exception as e:
                    if tentativa == 3:
                        raise RuntimeError(f'nao revelou a aba {ws.Name} (estrutura travada: '
                                           f'{self.wb.ProtectStructure}): {e}')
                    time.sleep(0.5)
        self.ex.xl.EnableEvents = True
        self.ex.xl.Calculation = -4105

    def fechar(self, salvar=False):
        self.ex.fechar(salvar)

    def run(self, macro, *a, teto=1500):
        return self.ex.run("'" + self.wb.Name + "'!" + macro, *a, teto=teto)

    def atualizar(self, teto=1500):
        """O nucleo do botao ATUALIZAR DADOS pela entrada de automacao (sem dialogo).
        'ERRO|...' vira excecao aqui, para o teste que espera falha."""
        t0 = time.time()
        r = str(self.run('mIntegracao.AtualizarDadosAutomatico', teto=teto))
        if r.startswith('ERRO|'):
            raise RuntimeError(r[5:])
        return r[3:], time.time() - t0

    def lo(self, nome):
        return pqlib.tabela(self.wb, nome)

    def ler(self, nome):
        # datas do COM vem com fuso; o teste compara com datas ingenuas
        out = []
        for r in pqlib.ler_tabela(self.lo(nome)):
            out.append({k: (v.replace(tzinfo=None) if hasattr(v, 'tzinfo') and getattr(v, 'tzinfo', None) else v)
                        for k, v in r.items()})
        return out

    def ws(self, nome):
        return self.wb.Worksheets(nome)

    def espec(self):
        """ADR-074: a aba do MOTOR (catalogo de analitos A4:A43, especificacoes, lote em analise). Depois da
        migracao chama Especificações -- a Analitos passou a ser a dos blocos por lote; antes, Analitos."""
        nomes = [w.Name for w in self.wb.Worksheets]
        return self.wb.Worksheets('Especificações' if 'Especificações' in nomes else 'Analitos')

    def cfg(self, chave, valor=None):
        """Le (e, com valor, grava) uma chave de tblConfigIntegracao, como o administrador faria."""
        lo = self.lo('tblConfigIntegracao')
        self.ws('Cfg_Integracao').Unprotect(_SENHA_ABAS)
        vals = lo.DataBodyRange.Value
        lin = [i for i, r in enumerate(vals, 1) if str(r[0]).strip().upper() == chave][0]
        cel = lo.DataBodyRange.Cells(lin, 2)
        antes = cel.Value
        if valor is not None:
            cel.Value = valor
        return antes

    def nome(self, n):
        return self.wb.Names(n).RefersToRange

    def final_por_id(self):
        return {r['ID_REGISTRO']: r for r in self.ler('tblCQ_Final')}

    def escrever_linha(self, tabela, valores):
        """Escreve na 1a linha vazia da tabela de entrada, celula a celula (dispara o evento)."""
        lo = self.lo(tabela)
        col0 = lo.ListColumns(1).DataBodyRange
        n = lo.ListRows.Count
        vals = col0.Value
        r = None
        for i in range(n):
            v = vals[i][0] if n > 1 else vals
            if v in (None, ''):
                r = i + 1
                break
        assert r, 'tabela de entrada cheia'
        for col, v in valores.items():
            lo.ListColumns(col).DataBodyRange.Cells(r, 1).Value = v
        return r

    def limpar_linha(self, tabela, coluna, valor):
        lo = self.lo(tabela)
        rng = lo.ListColumns(coluna).DataBodyRange
        vals = rng.Value
        for i, v in enumerate(vals, start=1):
            if v[0] == valor:
                rng.Cells(i, 1).ClearContents()       # o evento limpa o resto da linha (reativacao)
                for c in lo.ListColumns:
                    try:
                        cel = c.DataBodyRange.Cells(i, 1)
                        if not cel.HasFormula:
                            cel.ClearContents()
                    except Exception:
                        pass
                return i
        return None

    def eng_saida(self):
        eng = self.ws('Eng_Saida')
        n = int(eng.Range('I1').Value or 0)
        if n == 0:
            return {'n': 0, 'runs': [], 'val': [], 'x': [], 'fil': [], 'flags': []}
        def bloco(r):
            v = r.Value                      # 1 celula -> escalar; 1 linha -> tupla de tuplas
            if not isinstance(v, tuple):
                return [[v]]
            return [list(l) for l in v]
        runs = [int(r[0]) for r in bloco(eng.Range(f'B3:B{2 + n}'))]
        val = bloco(eng.Range(eng.Cells(3, 25), eng.Cells(2 + n, 24 + self.nlv)))
        x = bloco(eng.Range(eng.Cells(3, 30), eng.Cells(2 + n, 38)))
        fil = [r[0] for r in bloco(eng.Range(f'X3:X{2 + n}'))]
        flags = bloco(eng.Range(eng.Cells(3, 3), eng.Cells(2 + n, 2 + 7 * self.nlv)))
        return {'n': n, 'runs': runs, 'val': val, 'x': x, 'fil': fil, 'flags': flags,
                'analito': eng.Range('C1').Value, 'lote': eng.Range('E1').Value, 'equip': eng.Range('S1').Value,
                'stamp': eng.Range('G1').Value}

    def painel_stats(self):
        """engPainel: uma linha por nivel -- n, media, DP, CV (o que o Painel mostra)."""
        rng = self.nome('engPainel').Value
        return [tuple(round(float(c), 9) if isinstance(c, float) else c for c in linha[:5]) for linha in rng]

    def estat_motor(self, analito, nivel):
        """n/media/DP da aba Estatistica para (analito, nivel)."""
        est = self.ws('Estatística')
        a = est.Range('A14:F133').Value
        for linha in a:
            if str(linha[0] or '').strip().upper() == analito.upper() and int(linha[1] or 0) == nivel:
                return linha[2], linha[3], linha[4]
        return None

    def bloco_repeticoes(self):
        est = self.ws('Estatística')
        v = est.Range('A145:B190').Value
        return {str(a).strip(): b for a, b in v if a not in (None, '')}


def stats(vals):
    n = len(vals)
    if n == 0:
        return 0, None, None
    m = sum(vals) / n
    sd = math.sqrt(sum((v - m) ** 2 for v in vals) / (n - 1)) if n > 1 else None
    return n, m, sd


def sha256_arquivo(caminho):
    """Hash do arquivo de entrada: o QA confere no fim que nada foi salvo nele."""
    h = hashlib.sha256()
    with open(caminho, 'rb') as f:
        for bloco in iter(lambda: f.read(1 << 20), b''):
            h.update(bloco)
    return h.hexdigest()


def sem_acento(s):
    return unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode('ascii')


def _txt(v):
    """Mesmo Txt() do Power Query: None/'' -> None; numero inteiro sem '.0'."""
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = str(v).strip()
    return t or None


def _so_digitos(t):
    return t != '' and all('0' <= c <= '9' for c in t)


def norm_id(v, prefixo):
    """Espelho do NormId de pq/DB_CQ_FINAL.m (como esta hoje)."""
    t = _txt(v)
    if t is None:
        return None
    u = t.upper().replace(' ', '')
    if _so_digitos(u):
        return prefixo + '-' + u
    if u.startswith('MAN_') and _so_digitos(u[4:]):
        return 'MAN_' + u[4:].rjust(4, '0')
    return u


def ids_manuais_derivados(linhas_manuais, prefixo):
    """IDs que a tblResultados_Manuais gera na final, pela regra do pq/DB_CQ_FINAL.m (M1/M2/Manuais):
    linha com qualquer campo preenchido = 1 resultado; ID fora do padrao MAN_nnnn -> MAN_INVALIDO_L<n>;
    ID repetido: vale a 1a linha, as seguintes ganham ~L<n>. <n> = linha da tabela (1 = 1a linha de dados)."""
    derivados = []
    for n, r in enumerate(linhas_manuais, start=1):
        campos = [r.get(c) for c in ('ID_REGISTRO', 'DATA', 'HORA', 'LOTE', 'NIVEL', 'ANALITO', 'RESULTADO')]
        if not any(_txt(c) is not None for c in campos):
            continue
        i = norm_id(r.get('ID_REGISTRO'), prefixo)
        ok = i is not None and i.startswith('MAN_') and _so_digitos(i[4:])
        derivados.append((n, i if ok else f'MAN_INVALIDO_L{n}'))
    prim = {}
    for n, i in derivados:
        prim.setdefault(i, n)
    return [i if prim[i] == n else f'{i}~L{n}' for n, i in derivados]


def ler_origem_seac(caminho, tabela):
    """Le a tabela do setor no DB_SEAC SEM Excel (openpyxl, somente leitura de arquivo): cabecalho e
    a coluna ID_ORIGEM. So e chamada em MODO_FONTE = SEAC (no modo historico a origem e vazia)."""
    import openpyxl
    import zipfile
    from openpyxl.utils import range_boundaries
    t0 = time.time()
    # a tarefa agendada salva o DB_SEAC a cada 2 min (o Excel grava num .tmp e troca de nome): no instante
    # da troca o arquivo "nao existe" ou esta truncado. Foi o que derrubou o T02 da entrega de 14/10/2026.
    for tentativa in range(6):
        try:
            wb = openpyxl.load_workbook(caminho, data_only=True, keep_vba=False, keep_links=False)
            break
        except (FileNotFoundError, PermissionError, zipfile.BadZipFile, EOFError, KeyError):
            if tentativa == 5:
                raise
            time.sleep(10)
    try:
        for ws in wb.worksheets:
            if tabela in ws.tables:
                c0, l0, c1, l1 = range_boundaries(ws.tables[tabela].ref)
                linhas = list(ws.iter_rows(min_row=l0, max_row=l1, min_col=c0, max_col=c1, values_only=True))
                cab = [str(c).strip() if c is not None else '' for c in linhas[0]]
                k = cab.index('ID_ORIGEM')
                return {'colunas': cab, 'id_origem': [l[k] for l in linhas[1:]], 'tempo_s': round(time.time() - t0, 1)}
        raise RuntimeError(f'tabela {tabela} nao encontrada em {caminho}')
    finally:
        wb.close()


# =============================================================================
def executar(produto, caminho, saida):
    hash0 = sha256_arquivo(caminho)
    q = QA(produto, caminho)
    try:
        wb = q.wb
        abas = [w.Name for w in wb.Worksheets]
        vbp = [c.Name for c in wb.VBProject.VBComponents]
        # ---------------------------------------------------------------- T01 estrutura / legado
        novas = ['DB', 'DB_ORGANIZADO', 'Digitar Resultados', 'Inativar', 'COMENTARIOS_TECNICOS',
                 'Principal - Resultados', 'QA_INTEGRACAO', 'Cfg_Integracao']
        legado = ['Importar', 'Resultados', 'EQC_Dados', 'DB_Resultados', 'Cfg_Status']
        mods_fora = ['mBanco', 'mImportar', 'mOperacao', 'frmCorrida', 'frmMassa', 'frmExcluir', 'frmConfigEstatistica']
        nomes = []
        for n in wb.Names:
            try:
                nomes.append(n.Name)
            except Exception:
                pass
        reg_cab = [q.ws('Registros').Cells(3, c).Value for c in range(1, 11)]
        ok = (all(a in abas for a in novas) and not any(a in abas for a in legado)
              and not any(m in vbp for m in mods_fora)
              and not any(n in nomes for n in ('regRep1', 'regRep2', 'regRep3', 'rData', 'rValor', 'capBanco'))
              and 'Rep 1' not in reg_cab)
        # um botao por aba de dados, com o MESMO nome da aba, em cada uma das quatro
        quatro = ['DB', 'Inativar', 'Digitar Resultados', 'Principal - Resultados']
        botoes = {}
        for a in quatro:
            if a in abas:
                textos = []
                for sh in q.ws(a).Shapes:
                    try:
                        textos.append(str(sh.TextFrame.Characters().Text).strip())
                    except Exception:
                        pass
                botoes[a] = [t for t in quatro if t in textos]
        ok_bot = all(set(botoes.get(a, [])) == set(quatro) for a in quatro)
        reg('T01b Botões: cada aba de dados tem os botões DB · Inativar · Digitar Resultados · Principal - Resultados '
            '(mesmo nome das abas)', ok_bot, botoes)
        reg('T01 Estrutura: abas novas presentes; LEGADO/IMPORTAR/Resultados/DB_Resultados/Cfg_Status removidas; '
            'Rep 1-3 removidas; módulos legados removidos', ok,
            {'abas_novas': [a for a in novas if a in abas], 'legado_restante': [a for a in legado if a in abas],
             'modulos_legados_restantes': [m for m in mods_fora if m in vbp], 'cabecalho_Registros': reg_cab})

        # ---------------------------------------------------------------- base: atualizacao 1
        resumo, t = q.atualizar()
        rec = q.ler('tblDB_Recebimento')
        fin = q.ler('tblCQ_Final')
        org = q.lo('tblDB_Organizado')
        # D17: o T02 compara com a ORIGEM. Linha a linha: ID_REGISTRO = PREFIXO_ID-ID_ORIGEM (a chave nasce da
        # origem). Em MODO SEAC le tambem o DB_SEAC (sem Excel) e exige: colunas da origem presentes no
        # recebimento na mesma ordem e todo ID da origem (com ID_ORIGEM) recebido -- o recebimento acumula.
        # Em MODO HISTORICO a origem e vazia por construcao (pq/SEAC_ORIGEM.m): fica dito na evidencia.
        prefixo = str(q.cfg('PREFIXO_ID') or '').strip().upper()
        modo = sem_acento(str(q.cfg('MODO_FONTE') or 'SEAC')).strip().upper()
        cols_rec = list(rec[0].keys()) if rec else []
        # unicidade sobre os IDs NAO nulos: linhas sem ID (D02) colapsariam num unico None no conjunto e
        # derrubariam o T02 por um defeito que nao e o dele (D02 e provado nas suites dos defeitos)
        ids_rec_lista = [r['ID_REGISTRO'] for r in rec if _txt(r['ID_REGISTRO']) is not None]
        ids_rec = set(ids_rec_lista)
        fora_regra, sem_id_rec = [], 0
        for r in rec:
            io = r.get('ID_ORIGEM')
            if _txt(r['ID_REGISTRO']) is None and _txt(io) is None:
                sem_id_rec += 1          # P-02/D02 (linha da origem sem ID): provado nas suites dos defeitos
                continue
            esp = f'{prefixo}-{int(io)}' if isinstance(io, (int, float)) else None
            if esp is None or r['ID_REGISTRO'] != esp:
                fora_regra.append((r['ID_REGISTRO'], io))
        ok_cols = cols_rec[:1] == ['ID_REGISTRO'] and cols_rec[-1:] == ['RECEBIDO_EM'] and 'ID_ORIGEM' in cols_rec
        ev_orig = {'modo_fonte': modo}
        ok_orig = True
        if modo == 'SEAC':
            try:
                o = ler_origem_seac(q.cfg('CAMINHO_DB_SEAC'), q.cfg('TABELA_ORIGEM'))
                ids_o, sem_id = set(), 0
                for v in o['id_origem']:
                    try:
                        ids_o.add(f'{prefixo}-{int(float(v))}')
                    except (TypeError, ValueError):
                        sem_id += 1
                faltam_o = sorted(ids_o - ids_rec)
                it = iter(cols_rec)
                cols_o = [c for c in o['colunas'] if c]
                ordem_ok = all(c in it for c in cols_o)
                ok_orig = bool(ids_o) and not faltam_o and ordem_ok
                ev_orig.update({'linhas_origem': len(o['id_origem']), 'ids_origem': len(ids_o),
                                'linhas_origem_sem_id': sem_id, 'ids_origem_nao_recebidos': faltam_o[:10],
                                'n_ids_origem_nao_recebidos': len(faltam_o), 'colunas_origem': cols_o,
                                'colunas_na_mesma_ordem': ordem_ok, 'tempo_leitura_origem_s': o['tempo_s']})
                if not ids_o:
                    ev_orig['falha'] = 'pré-condição ausente: origem lida sem nenhum ID_ORIGEM'
            except Exception as ex_o:
                ok_orig = False
                ev_orig['falha'] = f'pré-condição ausente: o teste não leu o DB_SEAC em MODO SEAC: {ex_o}'
        else:
            ev_orig['origem'] = ('não lida: MODO_FONTE=HISTORICO devolve a origem vazia (pq/SEAC_ORIGEM.m); '
                                 'conferida a regra ID_REGISTRO = PREFIXO_ID-ID_ORIGEM linha a linha')
        reg('T02 DB_RECEBIMENTO recebe o DB_SEAC com as colunas do DB_SEAC + ID_REGISTRO + RECEBIDO_EM',
            len(ids_rec_lista) > 0 and len(ids_rec) == len(ids_rec_lista) and bool(prefixo) and ok_cols and not fora_regra and ok_orig,
            {'linhas': len(rec), 'linhas_com_ID': len(ids_rec_lista), 'colunas': cols_rec, 'ids_unicos': len(ids_rec),
             'PREFIXO_ID': prefixo,
             'ids_fora_da_regra_PREFIXO-ID_ORIGEM': fora_regra[:10], 'n_fora_da_regra': len(fora_regra),
             'linhas_sem_ID_no_recebimento': sem_id_rec, 'origem': ev_orig})
        cols_org = [c.Name for c in org.ListColumns]
        reg('T03 DB_ORGANIZADO horizontal (uma coluna por analito)', org.ListRows.Count > 0 and len(cols_org) > 12,
            {'linhas': org.ListRows.Count, 'colunas': cols_org[:12] + ['...'], 'n_colunas': len(cols_org)})
        ids = [r['ID_REGISTRO'] for r in fin]
        obrig = ['ID_REGISTRO', 'DATA', 'RUN', 'NIVEL', 'LOTE', 'ANALITO', 'RESULTADO', 'ORIGEM_RESULTADO', 'STATUS_ANALITICO',
                 'PARTICIPA_ESTATISTICA', 'REGISTRAR_RESULTADO_NO_LJ', 'TIPO_PLOTAGEM_LJ', 'COMENTARIO_TECNICO']
        part = collections.Counter((r['EQUIPAMENTO'], r['LOTE'], r['NIVEL'], r['ANALITO'], r['RUN'])
                                   for r in fin if r['PARTICIPA_ESTATISTICA'] == 'SIM')
        # D17: por CONJUNTO (e nao len(fin) >= len(rec)): IDs(Final) = Recebimento(ID nao nulo) U manuais
        # derivados (pela regra do PQ), sem sobra nem falta
        man_lin = q.ler('tblResultados_Manuais')
        man_der = ids_manuais_derivados(man_lin, prefixo)
        rec_ids_ok = {r['ID_REGISTRO'] for r in rec if _txt(r['ID_REGISTRO']) is not None}
        esperado_fin = rec_ids_ok | set(man_der)
        sobras = sorted(str(i) for i in set(ids) - esperado_fin)
        faltas = sorted(str(i) for i in esperado_fin - set(ids))
        ok = (len(ids) == len(set(ids)) and all(c in fin[0] for c in obrig) and not sobras and not faltas
              and len(man_der) == len(set(man_der)) and len(fin) == len(rec_ids_ok) + len(man_der)
              and not any(v > 1 for v in part.values()))
        reg('T04 DB_CQ_FINAL: uma linha por resultado, ID único, campos obrigatórios, <=1 participante por corrida/nível',
            ok, {'linhas': len(fin), 'colunas': len(fin[0]), 'ids_unicos': len(set(ids)),
                 'conjunto': {'recebimento_com_ID': len(rec_ids_ok), 'manuais_derivados': len(man_der),
                              'manuais_exemplo': man_der[:5], 'sobras_na_final': sobras[:10], 'n_sobras': len(sobras),
                              'faltas_na_final': faltas[:10], 'n_faltas': len(faltas)},
                 'status': dict(collections.Counter(r['STATUS_ANALITICO'] for r in fin)),
                 'plotagem': dict(collections.Counter(r['TIPO_PLOTAGEM_LJ'] for r in fin)),
                 'tempo_atualizacao_s': round(t, 1), 'resumo': resumo})
        base_ids = {r['ID_REGISTRO']: (r['RUN'], r['STATUS_ANALITICO']) for r in fin}

        # ---------------------------------------------------------------- escolha do resultado real (visivel no LJ)
        # periodo do Painel = o periodo em que o lote em analise TEM dado (o lote cadastrado
        # pode ser antigo; os recentes ainda nao estao cadastrados -- ver QA I03)
        v_lote = q.wb.Application.Evaluate('loteAnalise')      # o nome devolve REFERENCIA, nao valor
        v_lote = v_lote.Value if hasattr(v_lote, 'Value') else v_lote
        lote_an = str(int(v_lote)) if isinstance(v_lote, float) else str(v_lote).strip()
        eq_pai = str(q.ws('Painel').Range('L4').Value) if q.bio else None
        # analito em tela = o que mais tem resultado no lote/equipamento em analise (o Painel
        # pode estar num analito cujo controle usa outro lote, ex. PCR na Bioquimica)
        import datetime as dtm
        cont = collections.Counter(r['ANALITO'] for r in fin if str(r['LOTE']) == lote_an
                                   and r['PARTICIPA_ESTATISTICA'] == 'SIM' and (eq_pai is None or r['EQUIPAMENTO'] == eq_pai))
        cadastro = [str(v[0] or '').strip() for v in q.espec().Range('A4:A43').Value]
        an_top = next((a for a, _ in cont.most_common() if a in cadastro), None)
        dts_lote = [r['DATA'] for r in fin if str(r['LOTE']) == lote_an and r['PARTICIPA_ESTATISTICA'] == 'SIM'
                    and (eq_pai is None or r['EQUIPAMENTO'] == eq_pai) and r['ANALITO'] == an_top]
        if dts_lote:
            q.ex.xl.EnableEvents = False
            pai = q.ws('Painel')
            pai.Unprotect(_SENHA_ABAS)
            pai.Range('B3').Value = cadastro.index(an_top) + 1
            # datas como NUMERO DE SERIE: o pywin32 converte datetime ingenuo por fuso (+3 h)
            serie = lambda d: float((d.replace(tzinfo=None) - dtm.datetime(1899, 12, 30)).days)
            pai.Range('G3').Value = serie(min(dts_lote))
            pai.Range('G4').Value = serie(max(dts_lote))
            q.ex.xl.EnableEvents = True
            q.run('mEstatistica.AtualizarEstatistica')
            q.run('RecalcularEstatPeriodo') if q.bio else None
        e0 = q.eng_saida()
        analito, lote = e0['analito'], e0['lote']
        alvo = None
        for i in range(e0['n'] - 1, -1, -1):
            if e0['fil'][i] == 1 and isinstance(e0['val'][i][0], float):
                alvo = (i, e0['runs'][i], e0['val'][i][0])
                break
        cands = [r for r in fin if r['ANALITO'] == analito and str(r['LOTE']) == str(lote) and int(r['NIVEL']) == 1
                 and alvo and int(r['RUN'] or 0) == alvo[1] and r['PARTICIPA_ESTATISTICA'] == 'SIM'
                 and (not q.bio or r['EQUIPAMENTO'] == e0['equip'])]
        reg('T05 Resultado real escolhido no LJ em tela (analito/lote/RUN)', bool(cands),
            {'analito': analito, 'lote': lote, 'equip': e0['equip'], 'slot': alvo, 'candidato': cands[0] if cands else None})
        if not cands:
            raise RuntimeError('sem resultado visivel no Painel para os testes de LJ')
        X = cands[0]
        xid, slot, xval = X['ID_REGISTRO'], alvo[0], alvo[2]
        st0 = q.painel_stats()
        rec_x0 = [r for r in rec if r['ID_REGISTRO'] == xid][0]

        # ---------------------------------------------------------------- ID estavel em varios refreshes
        # D17: compara (RUN, STATUS) por ID depois de CADA uma das atualizacoes 2 e 3 contra a 1a
        difs6, tempos6, tam6 = [], [round(t, 1)], [len(base_ids)]
        for k in range(2):
            _, tk = q.atualizar()
            tempos6.append(round(tk, 1))
            fin2 = q.final_por_id()
            tam6.append(len(fin2))
            est_k = {i: (r['RUN'], r['STATUS_ANALITICO']) for i, r in fin2.items()}
            # MODO SEAC ao vivo: so IDs NOVOS podem aparecer (chegaram do DB_SEAC durante o teste); todo ID da
            # base continua com o mesmo RUN e STATUS
            for i in set(base_ids):
                if base_ids.get(i) != est_k.get(i):
                    difs6.append({'atualizacao': k + 2, 'ID': i, 'antes': base_ids.get(i), 'depois': est_k.get(i)})
        ok = not difs6 and all(n >= len(base_ids) for n in tam6) and len(base_ids) > 0
        reg('T06 ID estável: mesmos IDs e mesmo RUN após 3 atualizações', ok,
            {'ids': len(fin2), 'ids_base': len(base_ids), 'linhas_por_atualizacao': tam6,
             'divergencias_RUN_STATUS': difs6[:10], 'n_divergencias': len(difs6), 'tempos_s': tempos6,
             'exemplo': (xid, (fin2.get(xid) or {}).get('RUN'), (fin2.get(xid) or {}).get('STATUS_ANALITICO'))})

        # ---------------------------------------------------------------- inativacao (soft-delete) sem comentario
        # so o numero (o evento normaliza) e o analito (ADR-070); SEM motivo: o T08 prova o E01
        q.escrever_linha('tblInativacao_NaoConformes', {'ID_REGISTRO': xid.split('-')[-1], 'ANALITO': X['ANALITO']})
        # a linha DESTE teste (a producao pode ja ter inativacoes reais antes dela)
        lin = [r for r in q.ler('tblInativacao_NaoConformes')
               if str(r['ID_REGISTRO'] or '').split('-')[-1] == xid.split('-')[-1]]
        q.atualizar()
        f = q.final_por_id()[xid]
        rec_x1 = [r for r in q.ler('tblDB_Recebimento') if r['ID_REGISTRO'] == xid][0]
        qa = q.ler('tblQA_Integracao')
        e01 = [r for r in qa if r['CODIGO'] == 'E01' and r['ID_REGISTRO'] == xid]
        reg('T07 Inativação por ID: soft-delete (origem intacta, registro continua, PARTICIPA=NÃO), checkbox padrão SIM, '
            'carimbo automático', f['STATUS_ANALITICO'] == 'INATIVADO' and f['PARTICIPA_ESTATISTICA'] == NAO
            and f['REGISTRAR_RESULTADO_NO_LJ'] == 'SIM' and f['TIPO_PLOTAGEM_LJ'] == 'X_VERMELHO'
            and rec_x0 == rec_x1 and lin and lin[0]['REGISTRAR - LJ'] is True and lin[0]['DATA_INATIVACAO'] and lin[0]['USUARIO'],
            {'linha_inativacao': lin[0] if lin else None, 'final': {k: f[k] for k in ('ID_REGISTRO', 'STATUS_ANALITICO',
             'PARTICIPA_ESTATISTICA', 'REGISTRAR_RESULTADO_NO_LJ', 'TIPO_PLOTAGEM_LJ', 'RESULTADO')}, 'origem_identica': rec_x0 == rec_x1})
        reg('T08 Governança: inativado SEM motivo nem comentário = QA ERRO E01 (FAIL de governança detectado)', bool(e01),
            {'achado': e01[0] if e01 else None})

        # ---------------------------------------------------------------- LJ: X vermelho
        e1 = q.eng_saida()
        st1 = q.painel_stats()
        sl = e1['runs'].index(alvo[1]) if alvo[1] in e1['runs'] else None
        calc = q.ws('Calc')
        xcol = calc.Cells(3 + sl, 24).Value if sl is not None else None          # Calc!X (N1 x1)
        valcol = calc.Cells(3 + sl, 6).Value if sl is not None else None         # Calc!F (N1 valor)
        ok = (sl is not None and e1['x'][sl][0] == xval and e1['val'][sl][0] in (None, '')
              and xcol == xval and valcol in (None, '') and e1['flags'][sl][6] in (None, ''))
        reg('T09 LJ: inativado com REGISTRAR-LJ=SIM aparece como X na posição da corrida, fora da série normal e do Westgard',
            ok, {'slot': sl, 'RUN': alvo[1], 'engXN1': e1['x'][sl][0] if sl is not None else None,
                 'engValN1': e1['val'][sl][0] if sl is not None else None, 'Calc_X': xcol, 'Calc_valor': valcol,
                 'veredicto_Westgard_N1': e1['flags'][sl][6] if sl is not None else None})
        # reconciliacao: TODO resultado elegivel e TODO X da tabela final, na janela, esta no LJ
        def reconciliar(e, fin_atual):
            pos = {r: i for i, r in enumerate(e['runs'])}
            faltam, sobram, x_faltam = [], 0, []
            esperados = set()
            for r in fin_atual.values():
                if r['ANALITO'] != analito or str(r['LOTE']) != str(lote):
                    continue
                if q.bio and r['EQUIPAMENTO'] != e0['equip']:
                    continue
                run = int(r['RUN'] or 0)
                if run not in pos:
                    continue
                i, nv = pos[run], int(r['NIVEL']) - 1
                if r['PARTICIPA_ESTATISTICA'] == 'SIM':
                    esperados.add((i, nv))
                    if e['val'][i][nv] != r['RESULTADO']:
                        faltam.append((r['ID_REGISTRO'], run, r['RESULTADO'], e['val'][i][nv]))
                elif r['TIPO_PLOTAGEM_LJ'] == 'X_VERMELHO':
                    if r['RESULTADO'] not in e['x'][i][nv * 3:nv * 3 + 3]:
                        x_faltam.append((r['ID_REGISTRO'], run, r['RESULTADO']))
            for i, linha in enumerate(e['val']):
                for nv, v in enumerate(linha):
                    if isinstance(v, float) and (i, nv) not in esperados:
                        sobram += 1
            return len(esperados), faltam, sobram, x_faltam
        n_esp, faltam, sobram, x_faltam = reconciliar(e1, q.final_por_id())
        reg('T09b Principal - Resultados -> Levey-Jennings: todo resultado que participa está no ponto da sua corrida/nível, '
            'nenhum ponto sem origem, todo inativado com REGISTRAR-LJ aparece como X',
            n_esp > 0 and not faltam and sobram == 0 and not x_faltam,
            {'pontos_conferidos': n_esp, 'divergentes': faltam[:5], 'pontos_sem_origem': sobram, 'X_ausentes': x_faltam[:5],
             'janela_corridas': e1['n']})
        try:
            png = os.path.join(os.path.dirname(caminho), f'LJ_{produto}_X_vermelho.png')
            q.ws('Painel').ChartObjects(1).Chart.Export(png)
            reg('T09c Imagem do gráfico com o X exportada para conferência visual', os.path.exists(png), {'arquivo': png})
        except Exception as ex_png:
            reg('T09c Imagem do gráfico com o X exportada para conferência visual', False, {'erro': str(ex_png)})
        # estatistica do Painel recalculada independentemente da saida do motor
        vals = [v[0] for v, fl in zip(e1['val'], e1['fil']) if fl == 1 and isinstance(v[0], float)]
        n_ind, m_ind, sd_ind = stats(vals)
        p1 = st1[0]
        ok = (p1[1] == n_ind and abs(p1[2] - m_ind) < 1e-9 and (sd_ind is None or abs(p1[3] - sd_ind) < 1e-9)
              and st0[0][1] == n_ind + 1)
        reg('T10 X sem impacto estatístico: n/média/DP do Painel = população SIM (recalculada à parte); n caiu 1',
            ok, {'antes': st0[0], 'depois': p1, 'independente': (n_ind, m_ind, sd_ind)})

        # serie do grafico: X vermelho, sem linha
        ch = q.ws('Painel').ChartObjects(1).Chart
        sx = [s for s in ch.SeriesCollection() if str(s.Name).startswith('Não conforme')]
        ok = bool(sx) and all(s.MarkerStyle == -4168 and s.Format.Line.Visible == 0 for s in sx)
        cor = sx[0].MarkerForegroundColor if sx else None
        reg('T11 Gráfico: série "Não conforme (X)" com marcador X vermelho e SEM linha ligando à série', ok and cor == 255,
            {'series': [s.Name for s in sx], 'marcador': [s.MarkerStyle for s in sx], 'cor_BGR': cor,
             'tamanho': [s.MarkerSize for s in sx]})

        # ---------------------------------------------------------------- comentario -> QA PASS
        q.escrever_linha('tblComentariosTecnicos', {'ID_REGISTRO': xid,
                                                    'COMENTARIO_TECNICO': 'QA automatizado: resultado fora do esperado, repetido.'})
        q.atualizar()
        f = q.final_por_id()[xid]
        e01b = [r for r in q.ler('tblQA_Integracao') if r['CODIGO'] == 'E01' and r['ID_REGISTRO'] == xid]
        reg('T12 Comentário técnico: com justificativa o QA passa (E01 some), TEM_JUSTIFICATIVA=SIM',
            not e01b and f['TEM_JUSTIFICATIVA'] == 'SIM' and f['GOVERNANCA'] == 'OK',
            {'COMENTARIO_TECNICO': f['COMENTARIO_TECNICO'], 'GOVERNANCA': f['GOVERNANCA']})

        # ---------------------------------------------------------------- REGISTRAR-LJ = NAO
        lo = q.lo('tblInativacao_NaoConformes')
        idx = [i for i, v in enumerate(lo.ListColumns('ID_REGISTRO').DataBodyRange.Value, 1) if v[0] == xid][0]
        lo.ListColumns('REGISTRAR - LJ').DataBodyRange.Cells(idx, 1).Value = False
        _, t13 = q.atualizar()
        fin13 = q.final_por_id()
        f = fin13[xid]
        e2 = q.eng_saida()
        st2 = q.painel_stats()
        sl2 = e2['runs'].index(alvo[1]) if alvo[1] in e2['runs'] else None
        # D17: a corrida PRECISA estar na janela (sem o slot a asserção passaria por vacuidade) e a varredura
        # cobre os 3 slots de X de TODOS os níveis da corrida: so pode haver X onde a final manda (X_VERMELHO
        # da mesma corrida); o desmarcado nao aparece nem como X nem como ponto normal do N1
        # ADR-081: o eixo so tem corridas com algum ponto plotavel. Se o desmarcado era o unico da corrida (ex.: a
        # corrida do dia so com o N1), ela SAI da janela -- correto, desde que a final confirme que nada mais
        # dessa corrida plota; com outro ponto plotavel na corrida, sumir e defeito
        restantes = [(int(r['NIVEL']), r['ID_REGISTRO'], r['TIPO_PLOTAGEM_LJ']) for r in fin13.values()
                     if r['TIPO_PLOTAGEM_LJ'] in ('NORMAL', 'X_VERMELHO') and r['ANALITO'] == analito
                     and str(r['LOTE']) == str(lote) and int(r['RUN'] or 0) == alvo[1]
                     and (not q.bio or r['EQUIPAMENTO'] == e0['equip'])]
        if sl2 is None:
            ok = (not restantes and f['TIPO_PLOTAGEM_LJ'] == 'NAO_PLOTAR' and f['PARTICIPA_ESTATISTICA'] == NAO
                  and xid in fin13 and f['STATUS_ANALITICO'] == 'INATIVADO' and f['REGISTRAR_RESULTADO_NO_LJ'] == NAO
                  and alvo[1] not in e2['runs'] and st2[0] == st1[0])
            reg('T13 REGISTRAR-LJ desmarcado: não plota, não participa, continua auditável; estatística igual ao estado X',
                ok, {'corrida_saiu_da_janela': True, 'pontos_plotaveis_restantes_na_corrida': restantes,
                     'RUN': alvo[1], 'janela_corridas': e2['n'], 'TIPO_PLOTAGEM_LJ': f['TIPO_PLOTAGEM_LJ'],
                     'STATUS_ANALITICO': f['STATUS_ANALITICO'], 'REGISTRAR_RESULTADO_NO_LJ': f['REGISTRAR_RESULTADO_NO_LJ'],
                     'painel_X': st1[0], 'painel_nao_plotar': st2[0], 'tempo_atualizacao_s': round(t13, 1)})
        else:
            x_lidos = sorted((nv + 1, e2['x'][sl2][nv * 3 + s]) for nv in range(q.nlv) for s in range(3)
                             if e2['x'][sl2][nv * 3 + s] not in (None, ''))
            x_esp = sorted((int(r['NIVEL']), r['RESULTADO']) for r in fin13.values()
                           if r['TIPO_PLOTAGEM_LJ'] == 'X_VERMELHO' and r['ANALITO'] == analito
                           and str(r['LOTE']) == str(lote) and int(r['RUN'] or 0) == alvo[1]
                           and (not q.bio or r['EQUIPAMENTO'] == e0['equip']))
            ok = (f['TIPO_PLOTAGEM_LJ'] == 'NAO_PLOTAR' and f['PARTICIPA_ESTATISTICA'] == NAO and xid in fin13
                  and f['STATUS_ANALITICO'] == 'INATIVADO' and f['REGISTRAR_RESULTADO_NO_LJ'] == NAO
                  and x_lidos == x_esp and e2['val'][sl2][0] in (None, '') and st2[0] == st1[0])
            reg('T13 REGISTRAR-LJ desmarcado: não plota, não participa, continua auditável; estatística igual ao estado X',
                ok, {'TIPO_PLOTAGEM_LJ': f['TIPO_PLOTAGEM_LJ'], 'STATUS_ANALITICO': f['STATUS_ANALITICO'],
                     'REGISTRAR_RESULTADO_NO_LJ': f['REGISTRAR_RESULTADO_NO_LJ'], 'slot_no_LJ': sl2, 'X_no_slot_niveis_x_3': x_lidos,
                     'X_esperados_pela_final': x_esp, 'valor_N1_no_slot': e2['val'][sl2][0],
                     'painel_X': st1[0], 'painel_nao_plotar': st2[0], 'tempo_atualizacao_s': round(t13, 1)})

        # ---------------------------------------------------------------- reabilitacao
        q.limpar_linha('tblInativacao_NaoConformes', 'ID_REGISTRO', xid)
        q.atualizar()
        linhas3 = q.ler('tblCQ_Final')
        fin3 = {r['ID_REGISTRO']: r for r in linhas3}
        f = fin3[xid]
        # MODO SEAC com o DB_SEAC de producao (05/10/2026): resultados novos chegam entre as atualizacoes
        # do teste -- "sem duplicar" e cada ID uma vez e nenhum ID da base perdido, nao contagem igual
        n_ids = len([r for r in linhas3 if r['ID_REGISTRO'] not in (None, '')])
        sem_dup = (n_ids == len({r['ID_REGISTRO'] for r in linhas3 if r['ID_REGISTRO'] not in (None, '')})
                   and set(base_ids) <= set(fin3))
        st3 = q.painel_stats()
        e3 = q.eng_saida()
        sl3 = e3['runs'].index(alvo[1])
        ok = (f['STATUS_ANALITICO'] == 'ATIVO' and f['PARTICIPA_ESTATISTICA'] == 'SIM' and f['TIPO_PLOTAGEM_LJ'] == 'NORMAL'
              and sem_dup and f['RUN'] == alvo[1] and e3['val'][sl3][0] == xval and st3[0] == st0[0])
        reg('T14 Reabilitação: apagar o ID volta ATIVO/NORMAL, mesmo ID, sem duplicar, estatística volta ao valor inicial',
            ok, {'final': {k: f[k] for k in ('ID_REGISTRO', 'STATUS_ANALITICO', 'PARTICIPA_ESTATISTICA', 'TIPO_PLOTAGEM_LJ', 'RUN')},
                 'linhas': len(fin3), 'linhas_base': len(base_ids), 'ids_unicos_e_base_contida': sem_dup,
                 'painel_inicial': st0[0], 'painel_reabilitado': st3[0]})

        # ---------------------------------------------------------------- manual MAN_0001
        dts = sorted({r['DATA_HORA'] for r in fin3.values() if r['ANALITO'] == analito and str(r['LOTE']) == str(lote)
                      and (not q.bio or r['EQUIPAMENTO'] == e0['equip'])})
        ult = dts[-1]
        dia = ult.date() if hasattr(ult, 'date') else ult
        import datetime as dtm
        mesmo_dia = [d for d in dts if d.date() == dia]
        hora_livre = dtm.time(23, 59)
        assert all(abs((dtm.datetime.combine(dia, hora_livre) - d).total_seconds()) > 3600 for d in mesmo_dia)
        man_valor = round(xval * 1.01, 2)
        q.escrever_linha('tblResultados_Manuais', {'DATA': dtm.datetime.combine(dia, dtm.time()), 'HORA': 23.0 / 24 + 59.0 / 1440,
                                                   'LOTE': str(lote), 'NIVEL': 1, 'ANALITO': analito, 'RESULTADO': man_valor,
                                                   'MOTIVO': 'Falha do interfaceamento',
                                                   # lancado depois da meia-noite (gate 4.4 quando o ultimo dia e HOJE)
                                                   'REGISTRADO_EM': dtm.datetime.combine(dia + dtm.timedelta(days=1),
                                                                                         dtm.time(0, 10))})
        man = [r for r in q.ler('tblResultados_Manuais') if r['ID_REGISTRO']]
        # ADR-092 (T15): em MODO SEAC chegam resultados novos durante a suite e o "ultimo dia" do manual pode passar do
        # Ate (G4) fixado no inicio -- a janela do Painel vai ate o dia do manual antes de conferir o LJ
        pai = q.ws('Painel')
        g4 = pai.Range('G4').Value
        serie_dia = float((dtm.datetime.combine(dia, dtm.time()) - dtm.datetime(1899, 12, 30)).days)
        g4_serie = float((g4.replace(tzinfo=None) - dtm.datetime(1899, 12, 30)).days) if hasattr(g4, 'year') else (
            float(g4) if isinstance(g4, (int, float)) else None)
        if g4_serie is not None and g4_serie < serie_dia:
            q.ex.xl.EnableEvents = False
            pai.Unprotect(_SENHA_ABAS)
            pai.Range('G4').Value = serie_dia
            q.ex.xl.EnableEvents = True
        q.atualizar()
        fin4 = q.final_por_id()
        fm = fin4.get('MAN_0001')
        e4 = q.eng_saida()
        vis = fm is not None and fm['RUN'] in e4['runs'] and e4['val'][e4['runs'].index(fm['RUN'])][0] == man_valor
        reg('T15 Resultado manual MAN_0001: ORIGEM=MANUAL, PARTICIPA=SIM, RUN pela mesma regra, aparece no LJ',
            fm is not None and fm['ORIGEM_RESULTADO'] == 'MANUAL' and fm['PARTICIPA_ESTATISTICA'] == 'SIM' and vis
            and man and man[0]['ID_REGISTRO'] == 'MAN_0001' and man[0]['USUARIO'],
            {'linha_manual': man[0] if man else None, 'final': fm and {k: fm[k] for k in ('ID_REGISTRO', 'ORIGEM_RESULTADO',
             'STATUS_ANALITICO', 'PARTICIPA_ESTATISTICA', 'RUN', 'RESULTADO')}, 'no_LJ': vis})

        # ---------------------------------------------------------------- manual que depois chega pelo interfaceamento
        cand = [r for r in fin4.values() if r['ORIGEM_RESULTADO'] == 'INTERFACEAMENTO' and r['STATUS_ANALITICO'] == 'ATIVO'
                and r['ANALITO'] == analito and str(r['LOTE']) == str(lote) and int(r['NIVEL']) == 1][-5]
        d = cand['DATA_HORA'] + dtm.timedelta(minutes=5)
        # o relacionado e o interfaceamento MAIS PROXIMO dentro da tolerancia (pq/DB_CQ_FINAL.m: Table.Min da distancia),
        # nao necessariamente o candidato: 20/10/2026, a retransmissao BIO-366010 (mesma amostra, 16 s depois) ficou a
        # 4,1 min do manual e o candidato a 4,4 min (o manual e gravado sem os segundos)
        hora_man = dtm.datetime.combine(d.date(), dtm.time(d.hour, d.minute))
        viz = [r for r in fin4.values() if r['ORIGEM_RESULTADO'] == 'INTERFACEAMENTO'
               and r['STATUS_ANALITICO'] in ('ATIVO', 'INATIVADO') and r['ANALITO'] == analito
               and str(r['LOTE']) == str(lote) and int(r['NIVEL']) == 1 and r['EQUIPAMENTO'] == cand['EQUIPAMENTO']
               and isinstance(r['DATA_HORA'], dtm.datetime)]
        esperado = min(viz, key=lambda r: abs((r['DATA_HORA'] - hora_man).total_seconds()))['ID_REGISTRO']
        q.escrever_linha('tblResultados_Manuais', {'DATA': dtm.datetime.combine(d.date(), dtm.time()),
                                                   'HORA': (d.hour * 60 + d.minute) / 1440.0, 'LOTE': str(lote), 'NIVEL': 1,
                                                   'ANALITO': analito, 'RESULTADO': cand['RESULTADO'],
                                                   'EQUIPAMENTO': cand['EQUIPAMENTO'], 'MOTIVO': 'Resultado não transmitido'})
        q.atualizar()
        fin5 = q.final_por_id()
        f2 = fin5.get('MAN_0002')
        fi = fin5[cand['ID_REGISTRO']]
        a01 = [r for r in q.ler('tblQA_Integracao') if r['CODIGO'] == 'A01' and r['ID_REGISTRO'] == 'MAN_0002']
        part5 = collections.Counter((r['EQUIPAMENTO'], r['LOTE'], r['NIVEL'], r['ANALITO'], r['RUN'])
                                    for r in fin5.values() if r['PARTICIPA_ESTATISTICA'] == 'SIM')
        ok = (f2 and f2['STATUS_ANALITICO'] == 'CONFLITO_MANUAL' and f2['PARTICIPA_ESTATISTICA'] == NAO
              and f2['ID_RELACIONADO'] == esperado and fi['STATUS_ANALITICO'] == 'ATIVO' and a01
              and not any(v > 1 for v in part5.values()))
        reg('T16 Duplicidade manual x interfaceamento (SUBSTITUI_ID vazio): chave (equip, matriz, lote, nível, analito, '
            'dia, ±30 min) -> CONFLITO_MANUAL; interfaceamento prevalece; QA A01; nada duplica em silêncio', ok,
            {'manual': f2 and {k: f2[k] for k in ('ID_REGISTRO', 'STATUS_ANALITICO', 'ID_RELACIONADO', 'MOTIVO_EXCLUSAO_AUTOMATICA')},
             'interface': {k: fi[k] for k in ('ID_REGISTRO', 'STATUS_ANALITICO')}, 'alerta': a01[0] if a01 else None})

        # ---------------------------------------------------------------- bloco de repeticoes 3/2/1
        est = q.ws('Estatística')
        lote_est = str(q.nome('Estat_Lote').Value)
        def valor_nome(n):
            try:
                v = q.wb.Names(n).RefersToRange.Value
            except Exception:
                v = q.wb.Application.Evaluate(n)
            if hasattr(v, 'year'):
                v = (v.replace(tzinfo=None) - dtm.datetime(1899, 12, 30)).days
            return float(v or 0)
        ini = valor_nome('Estat_Ini_Efetiva')
        fim_ = valor_nome('Estat_Fim_Efetiva')
        equip = str(q.ws('Painel').Range('L4').Value) if q.bio else None
        nomes_an = ['WBC', 'RBC', 'HGB'] if not q.bio else ['Glicose', 'Ureia', 'Creatinina']
        alvo_q = dict(zip(nomes_an, (3, 2, 1)))

        def no_filtro(r):
            d = r['DATA']
            dserial = (d - dtm.datetime(1899, 12, 30)).days if hasattr(d, 'year') else 0
            return (str(r['LOTE']) == lote_est and (ini == 0 or dserial >= ini) and (fim_ == 0 or dserial < int(fim_) + 1)
                    and (equip is None or r['EQUIPAMENTO'] == equip))
        def pool_de(a):
            return [r for r in fin5.values() if r['ANALITO'] == a and r['PARTICIPA_ESTATISTICA'] == 'SIM' and int(r['NIVEL']) == 1
                    and r['ORIGEM_RESULTADO'] == 'INTERFACEAMENTO' and no_filtro(r)]
        # pre-condicao (26/11/2026): o filtro da Estatistica vem do estado da producao; se o lote escolhido no Painel nao
        # tem dados no periodo filtrado, o teste poe o Painel em Tudo NA COPIA (ADR-105: a Estatistica segue o
        # Painel). Nao muda o criterio verificado.
        if any(len(pool_de(a)) < k for a, k in alvo_q.items()):
            anos = sorted({r['DATA'].year for r in fin5.values() if str(r['LOTE']) == lote_est and r['ANALITO'] in alvo_q
                           and hasattr(r['DATA'], 'year')})
            if anos:
                # ADR-105: o periodo da Estatistica e o do Painel (K4 desbloqueada)
                q.ws('Painel').Range('K4').Value = 'Tudo (sem filtro)'
                q.ex.esperar()
                q.atualizar()
                ini = valor_nome('Estat_Ini_Efetiva')
                fim_ = valor_nome('Estat_Fim_Efetiva')
        antes_est = {a: q.estat_motor(a, 1) for a in nomes_an}
        # o bloco ja pode ter repeticoes reais da producao (ex.: inativacao 1-3s de 26/11/2026): conta-se o ACRESCIMO
        bloco0 = q.bloco_repeticoes()
        escolhidos = {}
        for a, k in alvo_q.items():
            pool = pool_de(a)
            escolhidos[a] = [r['ID_REGISTRO'] for r in pool[:k]]
            for i in escolhidos[a]:
                q.escrever_linha('tblInativacao_NaoConformes', {'ID_REGISTRO': i, 'ANALITO': a})
                q.escrever_linha('tblComentariosTecnicos', {'ID_REGISTRO': i, 'COMENTARIO_TECNICO': 'QA: repetição registrada.'})
        _, t17 = q.atualizar()
        bloco = q.bloco_repeticoes()
        def acresc(a):
            return float(bloco.get(a) or 0) - float(bloco0.get(a) or 0)
        ok = (all(len(escolhidos[a]) == k and acresc(a) == k for a, k in alvo_q.items())
              and not any(acresc(a) for a in bloco if a not in alvo_q))
        reg(f'T17 Estatística: bloco RESULTADOS NÃO CONFORMES / REPETIÇÕES conta +{alvo_q}', ok,
            {'bloco': {a: bloco.get(a) for a in nomes_an}, 'antes': {a: bloco0.get(a) for a in nomes_an},
             'outros_alterados': {a: acresc(a) for a in bloco if a not in alvo_q and acresc(a)},
             'ids': escolhidos, 'filtro': {'lote': lote_est, 'ini': ini, 'fim': fim_, 'equip': equip}})
        # estatistica antes x depois, recalculada independentemente
        fin6 = q.final_por_id()
        res = {}
        okc = True
        for a in nomes_an:
            depois = q.estat_motor(a, 1)
            if not q.bio:
                # ADR-105: mesmo criterio da Bioquimica (periodo do Painel por dia)
                pop = [r['RESULTADO'] for r in fin6.values() if r['ANALITO'] == a and int(r['NIVEL']) == 1
                       and r['PARTICIPA_ESTATISTICA'] == 'SIM' and no_filtro(r)]
            else:
                pop = [r['RESULTADO'] for r in fin6.values() if r['ANALITO'] == a and int(r['NIVEL']) == 1
                       and r['PARTICIPA_ESTATISTICA'] == 'SIM' and no_filtro(r)]
            n_i, m_i, sd_i = stats(pop)
            res[a] = {'antes': antes_est[a], 'depois': depois, 'independente': (n_i, m_i, sd_i)}
            # D17: sem a linha "antes" a queda exata nao e conferida -> FAIL, nunca pulo calado
            if not antes_est[a] or antes_est[a][0] in (None, ''):
                okc = False
                res[a]['falha'] = 'pré-condição ausente: Estatística sem n antes da inativação'
                continue
            if depois is None or depois[0] in (None, '') or n_i == 0:
                okc = False
                res[a]['falha'] = 'pré-condição ausente: Estatística ou população independente vazia depois'
                continue
            if int(depois[0]) != n_i or abs(float(depois[1]) - m_i) > 1e-6:
                okc = False
            # D17: DP tambem (amostral n-1; com n<2 o motor devolve 0)
            dp_m = depois[2]
            if sd_i is None:
                if dp_m not in (None, '', 0, 0.0):
                    okc = False
                    res[a]['falha_DP'] = f'n<2: DP esperado 0/vazio, motor {dp_m}'
            elif dp_m in (None, '') or abs(float(dp_m) - sd_i) > 1e-9 * max(1.0, abs(sd_i)):
                okc = False
                res[a]['falha_DP'] = f'DP do motor {dp_m} x independente {sd_i}'
            if int(antes_est[a][0]) - int(depois[0]) != alvo_q[a]:
                okc = False
                res[a]['falha_queda'] = f'n caiu {int(antes_est[a][0]) - int(depois[0])}, esperado {alvo_q[a]}'
        res['tempo_atualizacao_T17_s'] = round(t17, 1)
        reg('T18 Estatística usa só PARTICIPA=SIM da DB_CQ_FINAL: n caiu exatamente o número de inativados; '
            'n/média batem com o cálculo independente', okc, res)

        # ---------------------------------------------------------------- idempotencia
        n0 = len(fin6)
        estado0 = {i: (r['RUN'], r['STATUS_ANALITICO'], r['TIPO_PLOTAGEM_LJ'], r['COMENTARIO_TECNICO']) for i, r in fin6.items()}
        tempos = []
        for k in range(4):
            _, tk = q.atualizar()
            tempos.append(round(tk, 1))
        fin7 = q.final_por_id()
        estado1 = {i: (r['RUN'], r['STATUS_ANALITICO'], r['TIPO_PLOTAGEM_LJ'], r['COMENTARIO_TECNICO']) for i, r in fin7.items()}
        # ADR-092 (T19): em MODO SEAC resultados novos do interfaceamento podem chegar entre as 4 atualizacoes; o que
        # importa e que NADA do que existia mude e que nenhum manual apareca do nada
        novos = [i for i in estado1 if i not in estado0]
        mudados = [i for i, v in estado0.items() if estado1.get(i) != v]
        reg('T19 Refresh idempotente (4x): mesma contagem, mesmos IDs/RUN, inativações, comentários e manuais mantidos',
            not mudados and not any(str(i).startswith('MAN_') for i in novos),
            {'linhas': [n0, len(fin7)], 'tempos_s': tempos, 'mudados': mudados[:8],
             'novos_do_interfaceamento': len(novos), 'manuais': [i for i in fin7 if i.startswith('MAN_')]})

        # ---------------------------------------------------------------- falha nao vira "concluida"
        cfg = q.lo('tblConfigIntegracao')
        q.ws('Cfg_Integracao').Unprotect(_SENHA_ABAS)      # o administrador edita a configuracao
        vals = cfg.DataBodyRange.Value
        lin_c = [i for i, r in enumerate(vals, 1) if r[0] == 'CAMINHO_DB_SEAC'][0]
        cam = cfg.DataBodyRange.Cells(lin_c, 2).Value
        stamp0 = q.ws('Eng_Saida').Range('G1').Value
        modo0 = q.cfg('MODO_FONTE', 'SEAC')                 # ADR-058: a falha de fonte e do modo normal
        cfg.DataBodyRange.Cells(lin_c, 2).Value = cam + '.NAO_EXISTE'
        erro = None
        try:
            q.atualizar()
        except Exception as ex:
            erro = str(ex)
        stamp1 = q.ws('Eng_Saida').Range('G1').Value
        n_falha = q.lo('tblCQ_Final').ListRows.Count
        cfg.DataBodyRange.Cells(lin_c, 2).Value = cam
        q.cfg('MODO_FONTE', modo0)
        reg('T20 Refresh síncrono: falha de camada PARA o processo, não diz "concluída", não atualiza gráfico/estatística',
            # a etapa citada: 'atualizar tblDB_Recebimento' (MOTOR_DADOS = PQ) ou 'ler o DB_SEAC' (VBA, ADR-079)
            erro is not None and ('DB_Recebimento' in erro or 'ler o DB_SEAC' in erro) and stamp0 == stamp1
            and n_falha == len(fin7),
            {'erro': (erro or '')[:300], 'carimbo_motor_inalterado': stamp0 == stamp1, 'linhas_final': n_falha})

        # ---------------------------------------------------------------- modo historico (ADR-058)
        # mesmo caminho INEXISTENTE do T20, agora com MODO_FONTE = Histórico (grafia acentuada,
        # de proposito -- item 7.4 do gate): o DB_SEAC nao e tocado, nada novo entra, nada
        # recebido se perde, o motor roda, e o modo nunca passa em silencio (resumo + A07 + log)
        modo0 = q.cfg('MODO_FONTE', 'Histórico')
        cfg.DataBodyRange.Cells(lin_c, 2).Value = cam + '.NAO_EXISTE'
        n_rec0 = q.lo('tblDB_Recebimento').ListRows.Count
        erro_h, resumo_h = None, ''
        try:
            resumo_h, _ = q.atualizar()
        except Exception as ex:
            erro_h = str(ex)
        cfg.DataBodyRange.Cells(lin_c, 2).Value = cam
        q.cfg('MODO_FONTE', modo0)
        fin_h = q.final_por_id()
        est_h = {i: (r['RUN'], r['STATUS_ANALITICO'], r['TIPO_PLOTAGEM_LJ'], r['COMENTARIO_TECNICO']) for i, r in fin_h.items()}
        a07 = [r for r in q.ler('tblQA_Integracao') if r['CODIGO'] == 'A07']
        stamp_h = q.ws('Eng_Saida').Range('G1').Value
        reg('T25 Modo histórico: sem DB_SEAC a atualização conclui sobre o já recebido (0 novos, nada perdido, '
            'mesmos IDs/RUN/inativações), motor roda, aviso no resumo e QA A07',
            erro_h is None and 'MODO HISTÓRICO' in resumo_h and 'novos nesta atualização: 0' in resumo_h
            and q.lo('tblDB_Recebimento').ListRows.Count == n_rec0 and est_h == estado1 and len(a07) == 1
            and stamp_h != stamp0,
            {'erro': (erro_h or '')[:300], 'recebidos': [n_rec0, q.lo('tblDB_Recebimento').ListRows.Count],
             'final_igual_T19': est_h == estado1, 'A07': [r['DETALHE'] for r in a07], 'motor_rodou': stamp_h != stamp0})

        # ---------------------------------------------------------------- auditoria
        al = q.ws('Audit_Log')
        ult_l = al.Cells(al.Rows.Count, 1).End(-4162).Row
        acoes = [al.Cells(r, 7).Value for r in range(max(4, ult_l - 60), ult_l + 1)]
        c = collections.Counter(acoes)
        reg('T21 Audit_Log: inativação, reativação, plotagem, manual e modo histórico registrados (ISO 15189 8.4)',
            c.get('RESULTADO_INATIVADO', 0) >= 1 and c.get('RESULTADO_REATIVADO', 0) >= 1 and c.get('PLOTAGEM_LJ_ALTERADA', 0) >= 1
            and any('MANUAL_INCLUIDO' in str(a) for a in acoes) and c.get('ATUALIZACAO_MODO_HISTORICO', 0) >= 1, dict(c))

        # ---------------------------------------------------------------- fonte unica (VBA e formulas)
        import re as _re
        proib = ('tblDB_Recebimento', 'tblDB_Organizado', 'tblResultados_Manuais', 'tblInativacao_NaoConformes',
                 'DB_SEAC', 'DB_Resultados', 'Importar', '"Resultados"')
        achados = []
        for comp in wb.VBProject.VBComponents:
            cm = comp.CodeModule
            n = cm.CountOfLines
            if not n:
                continue
            txt = cm.Lines(1, n)
            for i, l in enumerate(txt.split('\r\n'), 1):
                s = l.strip()
                if s.startswith("'"):
                    continue
                # ADR-079: o motor de DADOS (mIntegracao + mEtl*: recebimento, Principal, QA, publicacao) le as
                # entradas por definicao; a regra continua valendo para todo CONSUMIDOR (motor, LJ, Estatistica)
                for p in proib:
                    if p in l and comp.Name != 'mIntegracao' and not comp.Name.startswith('mEtl'):
                        achados.append(f'{comp.Name}:{i}: {s[:90]}')
        for nm in ('Calc', 'Painel', 'Estatística', 'Eng_Saida', 'Liberação', 'Eventos_Westgard'):
            ur = q.ws(nm).UsedRange
            fs = ur.Formula
            for linha in fs:
                for fcel in linha:
                    if isinstance(fcel, str) and fcel.startswith('=') and any(p.strip('"') in fcel for p in proib):
                        achados.append(f'{nm}: {fcel[:90]}')
        reg('T22 Fonte única: nenhum módulo analítico nem fórmula de LJ/Estatística lê DB_SEAC, DB_RECEBIMENTO, manual, '
            'inativação, Resultados, Importar ou DB_Resultados (o motor de dados mIntegracao/mEtl* é a exceção, ADR-079)',
            not achados, achados[:20])

        # ---------------------------------------------------------------- compilacao e formularios
        modulo = wb.VBProject.VBComponents.Add(1)
        modulo.CodeModule.AddFromString(
            'Public Function QA_Forms() As String\r\n'
            '    Dim f As Object, s As String, nome As Variant\r\n'
            '    For Each nome In Array("frmAssinar", "frmDev")\r\n'
            '        Set f = VBA.UserForms.Add(nome): s = s & nome & ";": Unload f\r\n'
            '    Next nome\r\n'
            '    QA_Forms = s\r\n'
            'End Function\r\n')
        nome_mod = modulo.Name
        forms = q.run(nome_mod + '.QA_Forms', teto=120)
        comp_ok = True
        try:
            ctl = wb.VBProject.VBE.CommandBars.FindControl(1, 578)     # Depurar > Compilar VBAProject
            feito = threading.Event()

            def cao():
                if not feito.wait(120):
                    q.ex.matar()
            threading.Thread(target=cao, daemon=True).start()
            if ctl is not None and ctl.Enabled:
                ctl.Execute()
            feito.set()
        except Exception as ex:
            comp_ok = False
            forms = f'{forms} | compilacao: {ex}'
        wb.VBProject.VBComponents.Remove(wb.VBProject.VBComponents(nome_mod))
        reg('T23 VBA compila (Depurar > Compilar) e os formulários que ficaram abrem', comp_ok and 'frmDev' in str(forms),
            {'formularios': forms})
    except Exception as ex_geral:
        # nenhum teste some calado: a interrupcao vira FAIL com o ponto exato, e o hash/JSON saem mesmo assim
        reg('T00 Execução interrompida: os testes seguintes a este ponto não rodaram', False,
            {'erro': f'{type(ex_geral).__name__}: {ex_geral}', 'traceback': traceback.format_exc()[-1500:]})
    finally:
        q.fechar(salvar=False)

    # ---------------------------------------------------------------- fechar e reabrir (copia propria)
    copia = caminho.replace('.xlsm', '_reabrir.xlsm')
    shutil.copy2(caminho, copia)
    q2 = None
    try:
        q2 = QA(produto, copia)
        r1, t1 = q2.atualizar()
        q2.fechar(salvar=True)          # salva SO a copia _reabrir (o T26 confere que a entrada nao mudou)
        q2 = None
        q2 = QA(produto, copia)
        r2, t2 = q2.atualizar()
        fin = q2.ler('tblCQ_Final')
        e = q2.eng_saida()
        ok = len(fin) > 0 and e['n'] > 0 and 'concluída' in r2
        reg('T24 Fechar, reabrir e atualizar: camadas, motor, LJ e Estatística funcionando', ok,
            {'linhas_final': len(fin), 'corridas_no_LJ': e['n'], 'tempo_1a_s': round(t1, 1), 'tempo_apos_reabrir_s': round(t2, 1),
             'resumo': r2})
    except Exception as ex_24:
        reg('T24 Fechar, reabrir e atualizar: camadas, motor, LJ e Estatística funcionando', False,
            {'erro': f'{type(ex_24).__name__}: {ex_24}', 'traceback': traceback.format_exc()[-1500:]})
    finally:
        if q2 is not None:
            q2.fechar(salvar=False)
    hash1 = sha256_arquivo(caminho)
    reg('T26 Segurança do teste: arquivo de entrada intacto (SHA-256 igual antes e depois; nada salvo nele)',
        hash0 == hash1, {'arquivo': caminho, 'sha256_antes': hash0, 'sha256_depois': hash1})
    if saida:
        with open(saida, 'w', encoding='utf-8') as f:
            json.dump(RES, f, ensure_ascii=False, indent=1, default=str)
    falhas = [r for r in RES if r['resultado'] == 'FAIL']
    print(f'\n=== {produto}: {len(RES) - len(falhas)} PASS / {len(falhas)} FAIL ===', flush=True)
    return falhas


if __name__ == '__main__':
    falhas = executar(sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else None)
    sys.exit(1 if falhas else 0)
