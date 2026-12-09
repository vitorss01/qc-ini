# -*- coding: utf-8 -*-
"""Senha de protecao das abas e da estrutura (ADR-108). Fonte unica, FORA do repositorio publico.

Le `.senha_abas.secrets` (nesta pasta; ignorado pelo git pela regra *.secrets) ou as variaveis de ambiente
QC_SENHA_ABAS / QC_SENHA_ABAS_ANTIGA. Formato do arquivo:
    NOVA=<senha atual das abas>
    ANTIGA=<senha anterior, aceita so para desproteger durante a troca>

SENHA           -> a que protege (e a que o VBA instalado usa)
SENHAS_ACEITAS  -> [nova, antiga] para desproteger arquivos ainda protegidos com a anterior
PLACEHOLDER     -> marcador no src/*.bas, trocado pela senha so na hora de importar o modulo no .xlsm
"""
import os

AQUI = os.path.dirname(os.path.abspath(__file__))
ARQ = os.path.join(AQUI, '.senha_abas.secrets')
PLACEHOLDER = '__SENHA_ABAS__'


def _ler():
    d = {}
    arq = ARQ
    if not os.path.exists(arq) and os.environ.get('QC_RAIZ'):   # copia limpa (git archive) da entrega
        arq = os.path.join(os.environ['QC_RAIZ'], '_arquitetura', 'integracao_dbseac', '.senha_abas.secrets')
    if os.path.exists(arq):
        with open(arq, encoding='utf-8') as f:
            for ln in f:
                if '=' in ln:
                    k, v = ln.rstrip('\r\n').split('=', 1)
                    d[k.strip().upper()] = v
    nova = os.environ.get('QC_SENHA_ABAS') or d.get('NOVA')
    antiga = os.environ.get('QC_SENHA_ABAS_ANTIGA') or d.get('ANTIGA')
    if not nova:
        raise SystemExit('senha_abas: crie %s (NOVA=...) ou defina QC_SENHA_ABAS' % ARQ)
    return nova, antiga


SENHA, SENHA_ANTIGA = _ler()
SENHAS_ACEITAS = [s for s in (SENHA, SENHA_ANTIGA) if s]


def aplicar(texto):
    """Troca o marcador do VBA pela senha (so em memoria, ao importar no .xlsm)."""
    return texto.replace(PLACEHOLDER, SENHA) if texto else texto


def desproteger(obj):
    """Unprotect de aba ou pasta tentando a nova e depois a antiga. Devolve a senha que abriu (ou None)."""
    for s in SENHAS_ACEITAS:
        try:
            obj.Unprotect(s)
            return s
        except Exception:
            continue
    try:
        obj.Unprotect()
        return ''
    except Exception:
        return None
