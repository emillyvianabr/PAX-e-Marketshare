#!/usr/bin/env python3
"""Acrescenta um mês novo em data/pax.csv e roda a validação.
Uso (valores em MILHARES, ponto decimal; BioParque e YupStar são opcionais):

  python scripts/adicionar_mes.py 2026-11 Bondinho=150.2 AquaRio=95.4 "Trem Corcovado"=90.1 Paineiras=104.8 YupStar=20.3
"""
import subprocess, sys
from datetime import date

ORDEM = ["Bondinho", "AquaRio", "Trem Corcovado", "Paineiras", "BioParque", "YupStar"]
if len(sys.argv) < 3:
    sys.exit(__doc__)
try:
    ano, mes = map(int, sys.argv[1].split("-"))
    data = date(ano, mes, 1).isoformat()
except ValueError:
    sys.exit("Mês inválido. Use AAAA-MM, ex.: 2026-11")

vals = {}
for arg in sys.argv[2:]:
    nome, _, v = arg.partition("=")
    if nome not in ORDEM:
        sys.exit(f"Atração desconhecida: {nome}. Use: {', '.join(ORDEM)}")
    try:
        vals[nome] = float(v.replace(",", "."))
    except ValueError:
        sys.exit(f"Valor inválido para {nome}: {v}")

txt = open("data/pax.csv", encoding="utf-8").read()
if any(l.startswith(data + ",") for l in txt.splitlines()):
    sys.exit(f"Já existem linhas de {data} em data/pax.csv. Edite-as à mão.")
novas = [f"{data},{n},{round(vals[n], 3)}" for n in ORDEM if n in vals]
with open("data/pax.csv", "w", encoding="utf-8", newline="\n") as f:
    f.write(txt.rstrip("\n") + "\n" + "\n".join(novas) + "\n")
print(f"{len(novas)} linhas acrescentadas em data/pax.csv")
sys.exit(subprocess.call([sys.executable, "scripts/validate.py"]))
