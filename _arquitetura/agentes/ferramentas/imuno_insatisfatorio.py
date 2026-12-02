# -*- coding: utf-8 -*-
"""imuno_insatisfatorio.py -- ADR-104 §2 na QC_Imunologia.xlsm (fora da cadeia do entregar.py).

Uso:  python imuno_insatisfatorio.py <QC_Imunologia.xlsm> [--aplicar]

So o ROTULO do Sigma < 3 na Estatistica (M7:M86 e legenda F3): "Inaceitável" -> "Insatisfatório". Faixas, calculos e VBA
nao mudam. Sem --aplicar: so a copia de trabalho e a conferencia. Com --aplicar: backup com sha, producao trocada pela
copia conferida (recusa se o arquivo estiver aberto ou tiver mudado).
"""
import hashlib
import os
import shutil
import sys
import tempfile
import time

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(AQUI, '..', '..', 'etapa1_multilote'))
import xlh  # noqa: E402


def sha(p):
    with open(p, 'rb') as f:
        return hashlib.sha256(f.read()).hexdigest()


def foto(wb):
    """Formulas e valores de todas as abas."""
    return {ws.Name: (ws.UsedRange.Address, ws.UsedRange.Formula, ws.UsedRange.Value2) for ws in wb.Worksheets}


def novo(v):
    return v.replace('Inaceitável', 'Insatisfatório').replace('inaceitável', 'insatisfatório') if isinstance(v, str) else v


def linhas(x):
    return [list(r) for r in x] if isinstance(x, tuple) else [[x]]


def main(prod, aplicar):
    sys.stdout.reconfigure(errors='replace')
    h0 = sha(prod)
    trab = os.path.join(tempfile.mkdtemp(prefix='imuno104_'), os.path.basename(prod))
    shutil.copy2(prod, trab)
    ex = xlh.Excel()
    print('EXCEL_PID', ex.pid, flush=True)
    try:
        wb = ex.abrir(trab)
        ex.xl.EnableEvents = False
        e = wb.Worksheets('Estatística')
        if e.ProtectContents:
            raise SystemExit('Estatística protegida: conferir antes')
        ex.xl.Calculate()
        antes = foto(wb)
        n = 0
        for c in [e.Range('F3')] + list(e.Range('M7:M86').Cells):
            f = str(c.Formula)
            if novo(f) != f:
                c.Formula = novo(f)
                n += 1
        ex.xl.Calculate()
        depois = foto(wb)
        dif = []
        for nome, (end, fa, va) in antes.items():
            _, fd, vd = depois[nome]
            for qual, x, y in (('formula', fa, fd), ('valor', va, vd)):
                for i, (a, b) in enumerate(zip(linhas(x), linhas(y))):
                    for j, (p, q) in enumerate(zip(a, b)):
                        esperado = novo(p) if nome == 'Estatística' else p
                        if q != esperado:
                            dif.append((nome, qual, i, j, str(p)[:40], str(q)[:40]))
        resto = [c.Address for c in e.UsedRange.Cells if 'inaceit' in str(c.Formula).lower()]
        print(f'celulas alteradas {n}; diferencas fora do rotulo {len(dif)} {dif[:4]}; restos {resto[:4]}', flush=True)
        if dif or resto:
            raise SystemExit('conferencia falhou -- nada foi salvo')
        if n == 0:
            print('nada a fazer')
            return
        wb.Save()
    finally:
        ex.fechar()
    if sha(trab) == h0:
        raise SystemExit('o Save nao chegou ao arquivo')
    print('copia conferida', trab, sha(trab)[:16])
    if not aplicar:
        return
    if sha(prod) != h0:
        raise SystemExit('a producao mudou: nao trocada')
    with open(prod, 'r+b'):                                # aberto no Excel = PermissionError antes de tocar em nada
        pass
    pasta = os.path.join(os.path.dirname(os.path.abspath(prod)), '_backup_pre_integracao_' + time.strftime('%Y-%m-%d_%H%M'))
    os.makedirs(pasta, exist_ok=True)
    bk = os.path.join(pasta, os.path.basename(prod))
    shutil.copy2(prod, bk)
    if sha(bk) != h0:
        raise SystemExit('backup com sha diferente: nao trocada')
    shutil.copy2(trab, prod)
    if sha(prod) != sha(trab):
        shutil.copy2(bk, prod)
        raise SystemExit('troca falhou: backup devolvido')
    print(f'TROCADA sha256 {sha(prod)} ({os.path.getsize(prod)} bytes) backup {pasta}')


if __name__ == '__main__':
    main(sys.argv[1], '--aplicar' in sys.argv)
