#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Teste para verificar se pypdf consegue ler PDFs locais
"""
import tempfile
import subprocess
import sys

script_leitura = (
    "import sys, pypdf\n"
    "leitor = pypdf.PdfReader(sys.argv[1])\n"
    "total = len(leitor.pages)\n"
    "indices = list(range(total)) if total <= 10 else [0, 1, total - 3, total - 2, total - 1]\n"
    "texto = '\\n'.join(leitor.pages[i].extract_text() or '' for i in indices if 0 <= i < total)\n"
    "sys.stdout.buffer.write(texto.encode('utf-8', errors='replace'))\n"
)

print("Script de leitura:")
print(script_leitura)