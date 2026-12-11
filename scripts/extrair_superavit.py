"""Saldo de superávit por fonte de recursos, a partir da planilha "Saldo por fonte AAAA.xls" (aba "Saldo Fonte"),
mantida pela Diretoria de Orçamento e atualizada pelo robô saldo_fonte (colunas P, Q e R).

Uso: python scripts/extrair_superavit.py <planilha .xls ou .xlsx> dados/superavit.json

Colunas usadas (localizadas pelo cabeçalho, linha com "FONTE"):
  A  ID    B  GR    C  FONTE (código TCE-PR)    D  DESCRIÇÃO DA FONTE   (A + B + C = código completo no sistema)
  O  SALDO DA FONTE 31/12/AAAA (superávit, confere com o SIM-AM)
  P  RAP CANCELADOS EM <exercício>    Q  SUPLEMENTADO <exercício>     R  SUPLEMENTAÇÕES EM ANDAMENTO <exercício>
  S  SALDO A SUPLEMENTAR = O + P − Q − R (+ ajuste manual, quando a fórmula da planilha tem um: campo 'ajuste')
Posição: célula "POSIÇÃO EM DD/MM/AAAA" (S2), gravada pelo robô saldo_fonte; "alterada": data e hora em que a
planilha foi salva pela última vez (pega alterações manuais, como um valor lançado em "em andamento").

Conferências: soma das linhas = linha TOTAL nas colunas O, P e Q.
"""
import json
import re
import sys
from datetime import datetime
from pathlib import Path


def ler_linhas(caminho):
    caminho = Path(caminho)
    if caminho.suffix.lower() == ".xls":
        import xlrd
        ws = xlrd.open_workbook(str(caminho)).sheet_by_name("Saldo Fonte")
        return [ws.row_values(i) for i in range(ws.nrows)]
    import openpyxl
    ws = openpyxl.load_workbook(caminho, data_only=True, read_only=True)["Saldo Fonte"]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def num(v):
    if v in (None, ""):
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def txt(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v if v is not None else "").strip()


def main(entrada, saida):
    L = ler_linhas(entrada)
    norm = lambda s: re.sub(r"\s+", " ", txt(s)).upper()
    hi = next(i for i, r in enumerate(L) if any(norm(c) == "FONTE" for c in r))
    H = [norm(c) for c in L[hi]]
    col = lambda f: next(j for j, h in enumerate(H) if f(h))
    cO = col(lambda h: h.startswith("SALDO DA FONTE"))
    cQ = col(lambda h: h.startswith("SUPLEMENTADO"))
    ex = re.search(r"\d{4}", H[cQ]).group(0)
    cP = col(lambda h: h.startswith("RAP CANCELADOS") and ex in h)
    cR = col(lambda h: h.startswith("SUPLEMENTAÇÕES EM ANDAMENTO"))
    cS = col(lambda h: h.startswith("SALDO A SUPLEMENTAR"))
    cC = col(lambda h: h == "FONTE")
    cD = col(lambda h: h.startswith("DESCRIÇÃO"))
    cB = col(lambda h: h == "GR")
    ano_saldo = re.search(r"\d{4}", H[cO]).group(0)
    posicao = None
    for r in L[:hi]:
        for c in r:
            m = re.search(r"POSIÇÃO EM (\d{2}/\d{2}/\d{4})", norm(c))
            if m:
                posicao = m.group(1)

    fontes, total, erros, avisos = [], None, [], []
    for r in L[hi + 1:]:
        a = norm(r[0]) if r else ""
        if a == "TOTAL":
            total = r
            break
        f = txt(r[cC])
        if not f:
            continue
        o, p, q, rr = (round(num(r[c]), 2) for c in (cO, cP, cQ, cR))
        # ajuste manual na fórmula da coluna S (ex.: "+5000+16000"): vira um campo próprio, para o saldo do
        # portal ser o mesmo da planilha e o ajuste ficar visível
        aj = round(num(r[cS]) - (o + p - q - rr), 2)
        if abs(aj) > 0.01:
            avisos.append(f"fonte {f}: ajuste manual de {aj:,.2f} na coluna S")
        else:
            aj = 0.0
        fontes.append([f, txt(r[cD]), o, p, q, rr, aj, txt(r[0]), txt(r[cB])])
    if total is None:
        erros.append("linha TOTAL não encontrada")
    else:
        for nome, c, k in (("saldo 31/12", cO, 2), ("RAP cancelados", cP, 3), ("suplementado", cQ, 4)):
            soma = sum(x[k] for x in fontes)
            if abs(soma - num(total[c])) > 0.05:
                erros.append(f"{nome}: soma das fontes {soma:,.2f} ≠ TOTAL {num(total[c]):,.2f}")
    if erros:
        print("ERRO na conferência da planilha de saldo por fonte:")
        print("\n".join(erros[:20]))
        sys.exit(1)
    # data em que a planilha foi salva pela última vez: mostra alterações manuais feitas depois da "POSIÇÃO EM"
    alterada = datetime.fromtimestamp(Path(entrada).stat().st_mtime).strftime("%d/%m/%Y %H:%M")
    out = {"posicao": posicao, "alterada": alterada, "ano_saldo": ano_saldo, "exercicio": ex,
           "cols": ["fonte", "descricao", "saldo", "rap_cancelado", "suplementado", "em_andamento", "ajuste", "id", "gr"],
           "fontes": fontes}
    json.dump(out, open(saida, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    t = [sum(x[k] for x in fontes) for k in (2, 3, 4, 5, 6)]
    for a in avisos:
        print("Aviso:", a)
    print(f"Superávit: {len(fontes)} fontes, posição {posicao}; saldo {t[0]:,.2f} + RAP {t[1]:,.2f} − suplementado "
          f"{t[2]:,.2f} − em andamento {t[3]:,.2f} + ajustes {t[4]:,.2f} = {t[0] + t[1] - t[2] - t[3] + t[4]:,.2f} — conferido")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
