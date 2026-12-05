#!/usr/bin/env python3
"""
Converte a planilha TABELA_OCUPACIONAL.xlsx (tabela salarial + aba de cargos) no arquivo data.js usado pelo site.

Como usar (quando a tabela mudar):
    pip install openpyxl
    python atualizar_dados.py TABELA_OCUPACIONAL.xlsx [FOLHA_GRUPO_OCUPACIONAL_EDUCACAO.xlsx]

A planilha da Educação (Professores) é opcional no comando: se não for informada, o script
procura na mesma pasta um .xlsx com "EDUCA" no nome.

Isso gera/atualiza o arquivo data.js na mesma pasta. Depois é só enviar
o novo data.js para o GitHub.
"""
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

ARQUIVO = sys.argv[1] if len(sys.argv) > 1 else "TABELA_OCUPACIONAL.xlsx"
SAIDA = Path(__file__).with_name("data.js")

# Colunas da planilha (A=0): B=ANO, C=GRUPO, D=HORAS, E=NÍVEL1, F=NÍVEL2, G=NÍVEL3,
# depois 78 colunas de salário (A, B0..B10, C0..C10, ... H0..H10) e por fim o ID.
COL_ANO, COL_GRUPO, COL_HORAS, COL_ESC, COL_NIVEL, COL_EXTRA = 1, 2, 3, 4, 5, 6
COL_INI_SAL = 7
COL_ID = 85  # número da tabela (bloco) dentro de cada grupo
CLASSES = ["A"] + [f"{c}{n}" for c in "BCDEFGH" for n in range(11)]
N_SAL = len(CLASSES)  # 78

wb = load_workbook(ARQUIVO, data_only=True, read_only=True)
ws = wb.worksheets[0]

linhas = []
for row in ws.iter_rows(min_row=1, max_row=2000, max_col=COL_ID + 1, values_only=True):
    ano = row[COL_ANO]
    # só aceita linhas de dados (ano numérico e salários numéricos)
    if not isinstance(ano, int):
        continue
    sal = row[COL_INI_SAL:COL_INI_SAL + N_SAL]
    if len(sal) != N_SAL or not all(isinstance(v, (int, float)) for v in sal):
        continue

    extra = row[COL_EXTRA]
    if isinstance(extra, str):
        m = re.search(r"R\$\s*([\d.]+,\d{2})", extra)
        base = float(m.group(1).replace(".", "").replace(",", ".")) if m else None
        pct = None
    else:
        base, pct = None, extra

    # Células fora da sequência (maiores que a seguinte): possível erro de digitação na planilha
    suspeitas = [i for i in range(N_SAL - 1) if sal[i] > sal[i + 1] + 0.01]

    linhas.append({
        "a": ano,
        "g": row[COL_GRUPO].replace("GRUPO OCUPACIONAL", "").strip(),
        "h": int(row[COL_HORAS]),
        "e": row[COL_ESC],
        "n": row[COL_NIVEL],
        "i": row[COL_ID] if len(row) > COL_ID else None,
        "b": base,
        "p": pct,
        "v": [round(float(v), 2) for v in sal],
        "x": suspeitas,
    })

# Valor-base de cada tabela (ano + id): vem da primeira linha do bloco, que traz "BASE R$ ..."
bases = {(l["a"], l["i"]): l["b"] for l in linhas if l["b"]}
for l in linhas:
    l["bb"] = bases.get((l["a"], l["i"]))

# Aba "TABELA CARGO-GRUPO OCUPACIONAL": colunas B=ID, C=CARGO, D=GRUPO, E=HORAS.
# O ID liga o cargo à tabela salarial (coluna CH da primeira aba) do mesmo grupo e carga horária.
ws2 = next((w for w in wb.worksheets if "CARGO" in w.title.upper()), wb.worksheets[1])
cargos = []
for row in ws2.iter_rows(min_row=1, max_row=2000, max_col=5, values_only=True):
    _, cid, nome, grupo, horas = row
    if not (isinstance(cid, (int, float)) and isinstance(horas, (int, float)) and nome and grupo):
        continue
    cargos.append({
        "id": int(cid),
        "c": " ".join(str(nome).split()),
        "g": str(grupo).replace("GRUPO OCUPACIONAL", "").strip(),
        "h": int(horas),
    })

# ---------------------------------------------------------------------------
# Planilha da Educação (PROFESSORES): colunas B=ANO, C=GRUPO, D=HORAS, E=NÍVEL1, F=NÍVEL2,
# G=NÍVEL3 (BASE ou % sobre a base) e H..O = classes A..H (só 8 classes, sem referências 0 a 10).
# As linhas com grupo "-" repetem os Grupos I a III em formato reduzido e não são usadas.
# Em 2024 a planilha traz duas versões; vale a última (a reajustada).
# ---------------------------------------------------------------------------
CLASSES_EDU = list("ABCDEFGH")
ORDEM_NIVEL = ["MAGISTÉRIO", "SUPERIOR", "ESPECIALIZAÇÃO", "MESTRADO", "DOUTORADO"]
arq_edu = sys.argv[2] if len(sys.argv) > 2 else None
if arq_edu is None:
    achados = [p for p in Path(__file__).parent.iterdir() if p.suffix.lower() == ".xlsx" and "educa" in p.name.lower()]
    arq_edu = str(achados[0]) if achados else None

educ = []
if arq_edu:
    wbe = load_workbook(arq_edu, data_only=True, read_only=True)
    reg = {}
    repetidas = 0
    for row in wbe.worksheets[0].iter_rows(min_row=1, max_row=5000, max_col=15, values_only=True):
        ano, grupo, horas, esc, nivel, extra = row[1:7]
        sal = row[7:15]
        if not (isinstance(ano, int) and grupo == "PROFESSORES" and isinstance(horas, (int, float))):
            continue
        if len(sal) != 8 or not all(isinstance(v, (int, float)) for v in sal):
            continue
        chave = (ano, int(horas), esc)
        repetidas += chave in reg
        reg[chave] = {
            "a": ano, "h": int(horas), "e": esc, "n": nivel,
            "p": None if extra == "BASE" else float(extra),
            "v": [round(float(v), 2) for v in sal],
        }
    bases = {(l["a"], l["h"]): l["v"][0] for l in reg.values() if l["p"] is None}
    for l in reg.values():
        l["bb"] = bases.get((l["a"], l["h"]))
        l["b"] = l["bb"] if l["p"] is None else None
        l["x"] = [i for i in range(7) if l["v"][i] > l["v"][i + 1] + 0.01]
    educ = sorted(reg.values(), key=lambda l: (l["a"], l["h"], ORDEM_NIVEL.index(l["e"]) if l["e"] in ORDEM_NIVEL else 99))
    for h in sorted({l["h"] for l in educ}):
        cargos.append({"id": 0, "c": "PROFESSOR MUNICIPAL", "g": "EDU", "h": h})
    print(f"Educação: {len(educ)} linhas de Professores ({repetidas} repetidas substituídas pela versão mais recente)")
else:
    print("AVISO: planilha da Educação não encontrada; os Professores NÃO entram no data.js.")

dados = {"classes": CLASSES, "linhas": linhas, "cargos": cargos, "classesEdu": CLASSES_EDU, "educ": educ}
SAIDA.write_text(
    "// Gerado por atualizar_dados.py — não edite à mão.\n"
    "const DADOS = " + json.dumps(dados, ensure_ascii=False, separators=(",", ":")) + ";\n",
    encoding="utf-8",
)
print(f"{len(linhas)} linhas de salário e {len(cargos)} cargos gravados em {SAIDA}")
print(f"{sum(1 for l in linhas if l['x'])} linhas com valores fora da sequência (marcadas com ⚠ no site)")
