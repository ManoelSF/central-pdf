# -*- coding: utf-8 -*-
"""Interpretar o que a pessoa digita para escolher páginas."""
import re


def interpretar_paginas(texto, total):
    """'1, 3-5, 8-, -1, ultima' → conjunto de índices 0-based (dentro de 0..total-1).
    Levanta ValueError para item inválido; itens fora do total são ignorados."""
    sel = set()
    for tok in [t for t in re.split(r"[;,\s]+", (texto or "").strip().lower()) if t]:
        if tok in ("ultima", "última", "last", "u"):
            sel.add(total - 1)
            continue
        m = re.fullmatch(r"(\d+)-(\d*)", tok)
        if m:
            ini = int(m.group(1))
            fim = int(m.group(2)) if m.group(2) else total
            if ini < 1 or fim < ini:
                raise ValueError(f"Intervalo inválido: “{tok}”")
            sel.update(range(ini - 1, min(fim, total)))
            continue
        m = re.fullmatch(r"-(\d+)", tok)
        if m:
            n = int(m.group(1))
            if n < 1:
                raise ValueError(f"Página inválida: “{tok}”")
            if n <= total:
                sel.add(total - n)
            continue
        if tok.isdigit():
            n = int(tok)
            if n < 1:
                raise ValueError(f"Página inválida: “{tok}”")
            if n <= total:
                sel.add(n - 1)
            continue
        raise ValueError(f"Não entendi “{tok}”. Use números, intervalos (3-5), 8- (até o fim), -1 (última) ou ultima.")
    return sel
