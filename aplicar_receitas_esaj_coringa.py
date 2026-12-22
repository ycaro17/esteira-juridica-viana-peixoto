# -*- coding: utf-8 -*-
"""Acrescenta ao receitas_tribunais.json as receitas genéricas do e-SAJ (ESAJ_*_1 e ESAJ_*_2).

- Nunca sobrescreve uma chave que já exista (as receitas por UF, como ESAJ_AM_1 e ESAJ_AL_1, continuam valendo).
- Faz backup do arquivo antes de gravar.
Uso:  python aplicar_receitas_esaj_coringa.py [caminho\\receitas_tribunais.json]
"""
import json
import os
import shutil
import sys
from datetime import datetime

PASTA = os.path.dirname(os.path.abspath(__file__))
ALVO = sys.argv[1] if len(sys.argv) > 1 else os.path.join(PASTA, "receitas_tribunais.json")
ORIGEM = os.path.join(PASTA, "receitas_esaj_coringa.json")

with open(ORIGEM, encoding="utf-8") as f:
    novas = json.load(f)
with open(ALVO, encoding="utf-8") as f:
    atuais = json.load(f)

agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
adicionadas, mantidas = [], []
for chave, registro in novas.items():
    if chave in atuais:
        mantidas.append(chave)
        continue
    registro["atualizado_em"] = agora
    atuais[chave] = registro
    adicionadas.append(chave)

if adicionadas:
    backup = ALVO + ".bak_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(ALVO, backup)
    with open(ALVO, "w", encoding="utf-8") as f:
        json.dump(atuais, f, ensure_ascii=False, indent=2)
    print(f"Backup: {backup}")
print("Adicionadas:", adicionadas or "nenhuma")
print("Já existiam (mantidas como estão):", mantidas or "nenhuma")
