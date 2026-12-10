# -*- coding: utf-8 -*-
"""codigo_atual.py -- instala de UMA vez todo o VBA versionado que mudou desde o ADR-057.

Os modulos se referenciam entre as entregas (mSeguranca chama mLotes e mEstatistica; mApp e mUI
chamam a protecao rapida do mSeguranca; mIntegracao chama mLotes...). Instalar um modulo por vez,
cada um no seu instalador, deixava o projeto sem compilar conforme a ORDEM. Aqui todos entram
juntos, conferidos contra a fonte e compilados; os instaladores (instalar_*.py) chamam esta
funcao e cuidam so da parte de planilha que e deles -- a ordem entre eles deixa de importar.
"""
import os

import instalar_integracao as ii

AQUI = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(AQUI, 'src')

# modulos padrao (fonte em src/<bio|hema> quando existe, senao src/comum)
MODULOS = ['mLotes', 'mApp', 'mIntegracao', 'mSeguranca', 'mEstatistica', 'mUI',
           'mWestgardKnowledge', 'mAuditoria',
           'mCEQ', 'mEQA', 'mPlanoQC',          # ADR-064: CEQ da incerteza; texto acentuado corrompido
           'mDados',                            # ADR-064 (auditoria): ultima data so do que participa
           'mQualidade']                        # ADR-103: regra institucional da Metrica Sigma (fonte versionada)
# modulos que podem ainda nao existir no arquivo (criados na primeira instalacao)
NOVOS = ['mIncerteza',                        # ADR-064
         'mLotesBlocos',                       # ADR-074: aba Analitos com um bloco por lote
         'mEtlReceb', 'mEtlCQ', 'mEtlQA', 'mEtlSync',   # ADR-079: camada de dados em VBA
         'mCarregando',                        # ADR-084: indicador das operacoes demoradas (frmCarregando)
         'mCalibracao',                        # ADR-084: calibracao registrada pelo ID do resultado (aba Registros)
         'mSenha', 'mUsuariosCentral',         # ADR-084: PBKDF2 com salt + copia do cadastro central de usuarios
         'mCEQForm',                           # ADR-087: registro e consulta do CEQ (janela frmCEQ)
         'mMaterialLote',                      # ADR-099: coluna Material do cadastro de lotes
         'mAlvosRef']                          # ADR-102: alvos por periodo + referencia da bula/Unity no Painel
# modulos de CLASSE (criados como classe se faltarem). ADR-070: a clsCht (eventos dos graficos do Painel)
# so existia dentro dos .xlsm; virou fonte versionada
CLASSES = ['clsCht']
# modulos de aba: (nome da aba, arquivo-fonte)
ABAS = [('Painel', 'Painel.cls'), ('Configuração', 'Configuracao.cls'),
        ('Registros', 'Registros.cls'),                  # ADR-084: ID do resultado -> calibracao
        ('Liberação', 'Liberacao.cls'),                  # ADR-113: assinatura por corrida (nome | data e hora | imagem)
        ('Estatística', 'Estatistica.cls'),              # ADR-088: Hema Ano De/Ate refaz C:F; Bio versionado (src/<produto>)
        ('EQA.CAP_Dados', 'EQADados.cls'),               # ADR-089: edicao direta = marca pendente + CEQ_ALTERADO
        ('EQA.Controllab_Dados', 'EQADados.cls'),
        ('Digitar Resultados', 'DigitarResultados.cls')]   # ADR-098: Change + SelectionChange (retrato dos IDs)
ESPEC = 'Especificações'


def abas(wb):
    """Modulos de aba. ADR-074: o MOTOR (antiga Analitos) chama Especificações depois da migracao e leva o
    modulo Especificacoes.cls (seletor do lote em edicao, ADR-073); a Analitos nova (blocos por lote) leva o
    Analitos.cls. Antes da migracao o motor ainda chama Analitos e e ele que leva o Especificacoes.cls."""
    nomes = [ws.Name for ws in wb.Worksheets]
    if ESPEC in nomes:
        return ABAS + [(ESPEC, 'Especificacoes.cls'), ('Analitos', 'Analitos.cls')]
    return ABAS + [('Analitos', 'Especificacoes.cls')]
PASTA = 'EstaPastaDeTrabalho.cls'


def normalizar(t):
    linhas = str(t).replace('\r\n', '\n').replace('\r', '\n').strip().split('\n')
    return '\n'.join(l.rstrip() for l in linhas)


def _fonte(d, nome):
    for pasta in (os.path.join(SRC, d), os.path.join(SRC, 'comum')):
        f = os.path.join(pasta, nome)
        if os.path.exists(f):
            return f
    raise SystemExit(f'fonte nao encontrada: {nome}')


def _trocar(wb, comp, fonte, criar):
    texto = ii.codigo(fonte)
    ii.substituir_codigo(wb.VBProject, comp, texto, criar=criar)
    cm = wb.VBProject.VBComponents(comp).CodeModule
    # VBA e insensivel a maiusculas e o VBE reescreve a caixa de identificador ja conhecido
    if ii._norm_vba(cm.Lines(1, cm.CountOfLines)) != ii._norm_vba(texto):     # caixa so fora das aspas
        raise SystemExit(f'{comp} no arquivo difere da fonte {fonte}')


def instalar(ex, wb, produto, log=print):
    """Troca o VBA pelo das fontes e EXIGE compilacao. Devolve a lista do que foi instalado."""
    d = 'bio' if produto.startswith('Bio') else 'hema'
    feitos = []
    for m in MODULOS:
        _trocar(wb, m, _fonte(d, m + '.bas'), criar=False)
        feitos.append(m)
    for m in NOVOS:
        _trocar(wb, m, _fonte(d, m + '.bas'), criar=True)
        feitos.append(m)
    for m in CLASSES:
        if m not in [c.Name for c in wb.VBProject.VBComponents]:
            wb.VBProject.VBComponents.Add(2).Name = m            # vbext_ct_ClassModule
        _trocar(wb, m, _fonte(d, m + '.cls'), criar=False)
        feitos.append(m)
    for aba, arq in abas(wb):
        cn = [ws.CodeName for ws in wb.Worksheets if ws.Name == aba][0]
        _trocar(wb, cn, _fonte(d, arq), criar=False)
        feitos.append(f'{cn} ({aba})')
    _trocar(wb, wb.CodeName, _fonte(d, PASTA), criar=False)
    feitos.append(wb.CodeName)
    log('   VBA identico a fonte: ' + ', '.join(feitos))
    # Compilar e OBRIGATORIO: com Interactive=False um erro de compilacao nao abre modal na
    # instalacao -- o comando so continua habilitado; o modal apareceria no 1o uso.
    if ii.compilar_vba(ex, wb) is not True:
        # 15/11/2026: o modulo do erro (painel ativo do VBE) recriado do zero, uma vez -- o texto ja e o da fonte e
        # foi conferido; so o estado compilado guardado no arquivo estava ruim. Erro de verdade continua falhando.
        comp = None
        try:
            cp = wb.VBProject.VBE.ActiveCodePane
            comp = cp.CodeModule.Parent.Name if cp is not None else None
        except Exception:                                   # noqa: BLE001
            comp = None
        fonte = None
        if comp:
            for m in MODULOS + NOVOS:
                if m == comp:
                    fonte = _fonte(d, m + '.bas')
        if not fonte or not ii.recriar_modulo(wb.VBProject, comp, ii.codigo(fonte)):
            raise SystemExit(f'VBA NAO COMPILOU (Depurar > Compilar continua habilitado; erro em {comp}) -- nada foi salvo')
        log(f'   {comp}: recriado do zero (estado compilado do arquivo) -- compilando de novo')
        _conferir(wb, comp, fonte)
        if ii.compilar_vba(ex, wb) is not True:
            raise SystemExit(f'VBA NAO COMPILOU nem com {comp} recriado -- nada foi salvo')
    return feitos


def _conferir(wb, comp, fonte):
    cm = wb.VBProject.VBComponents(comp).CodeModule
    if ii._norm_vba(cm.Lines(1, cm.CountOfLines)) != ii._norm_vba(ii.codigo(fonte)):
        raise SystemExit(f'{comp} no arquivo difere da fonte {fonte}')
