# -*- coding: utf-8 -*-
"""PREPARAR P/ PROTOCOLO: numerar folhas, reduzir/dividir por MB, OCR, endireitar, páginas por folha, substituir, página em branco."""
import os
import re
import io
import json
import shutil
import unicodedata
import threading
import concurrent.futures
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, simpledialog
from pathlib import Path
from PIL import Image, ImageTk
import difflib
import bisect
import fitz
import pytesseract
import pandas as pd
from pytesseract import Output as _TessOutput
import pymupdf
from modulos_central.nucleo import (
    AbaBase, aplicar_compressao, resolver_origem)
from modulos_central.paginas_util import interpretar_paginas
from modulos_central import pdf_extras as X

# ──────────────────────────────────────────────────────────────────────────────
#  FERRAMENTAS PARA PREPARAR PDFs (numerar folhas, reduzir/dividir, OCR, endireitar,
#  páginas por folha) + SUBSTITUIR PÁGINA + PÁGINA EM BRANCO EM QUALQUER POSIÇÃO
# ──────────────────────────────────────────────────────────────────────────────
def _texto_latin1(s: str) -> str:
    """A fonte padrão (Helvetica) só tem o alfabeto latino: troca o que não existir por '?'."""
    return str(s).encode("latin-1", "replace").decode("latin-1")



def inserir_texto_visual(page, x, y, texto, tamanho=10, cor=(0, 0, 0), invisivel=False):
    """Escreve `texto` com a linha de base em (x, y), medidos como o USUÁRIO VÊ a página
    (já considerando a rotação da página). Com invisivel=True grava só a camada de texto (OCR)."""
    ponto = fitz.Point(x, y) * page.derotation_matrix
    page.insert_text(ponto, _texto_latin1(texto), fontsize=tamanho, fontname="helv", color=cor,
                     rotate=page.rotation, render_mode=3 if invisivel else 0)



def _tesseract_ok() -> bool:
    try:
        pytesseract.get_tesseract_version()
        return True
    except Exception:
        return False



class AbaPDFLote(AbaBase):
    """Base das ferramentas que tratam cada PDF de uma pasta (ou UM arquivo, pelo botão 📄)
    e gravam o resultado em outro arquivo — o original nunca é alterado."""

    SUFIXO_PADRAO = "_ajustado"
    TEXTO_BOTAO = "Executar"

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_sufixo = tk.StringVar(value=config.get("sufixo", self.SUFIXO_PADRAO))

    # ── interface ────────────────────────────────────────────────────────────
    def _bloco_arquivos(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Arquivos ")
        frm.pack(fill="x", **self.pad)
        self._criar_linha_selecao(frm, "Pasta com os PDFs:", self.var_entrada, 0, unico=True)
        self._criar_linha_selecao(frm, "Pasta de saída:", self.var_saida, 1)
        ttk.Label(frm, text="Sufixo do arquivo novo:").grid(row=2, column=0, sticky="w", **self.pad)
        f = ttk.Frame(frm)
        f.grid(row=2, column=1, sticky="w")
        ttk.Entry(f, textvariable=self.var_sufixo, width=18).pack(side="left", padx=10)
        ttk.Label(f, text="Ex.: relatório.pdf → relatório_ajustado.pdf.  O original NÃO é alterado.",
                  style="Suave.TLabel").pack(side="left")
        ttk.Label(frm, text="Pasta de saída vazia = a mesma pasta do original.  📄 = processar um arquivo só.",
                  style="Suave.TLabel").grid(row=3, column=1, sticky="w", padx=10)
        return frm

    def _botao_e_log(self, altura_log=10):
        self.btn_executar = ttk.Button(self._conteudo, text=self.TEXTO_BOTAO, command=self._iniciar_thread)
        self.btn_executar.pack(pady=8)
        self._criar_area_log(height=altura_log)

    def _config_base(self) -> dict:
        return {"entrada": self._persistente(self.var_entrada), "saida": self.var_saida.get(),
                "sufixo": self.var_sufixo.get()}

    def obter_config(self) -> dict:
        return self._config_base()

    def _pasta_destino_atual(self):
        return self.var_saida.get().strip() or resolver_origem(self.var_entrada.get())[0]

    # ── apoio ────────────────────────────────────────────────────────────────
    def _listar(self):
        pasta, unico = resolver_origem(self.var_entrada.get())
        if not os.path.isdir(pasta):
            return []
        suf = self.var_sufixo.get().strip()
        nomes = []
        for f in sorted(os.listdir(pasta), key=str.lower):
            if not f.lower().endswith(".pdf"):
                continue
            if unico is not None:
                if f == unico:
                    nomes.append(f)
            elif not (suf and os.path.splitext(f)[0].endswith(suf)):     # não reprocessa os próprios resultados
                nomes.append(f)
        return nomes

    def _caminho_saida(self, nome_pdf, extra=""):
        pasta, _ = resolver_origem(self.var_entrada.get())
        destino = self.var_saida.get().strip() or pasta
        os.makedirs(destino, exist_ok=True)
        base = os.path.splitext(nome_pdf)[0] + self.var_sufixo.get().strip() + extra
        cand, n = os.path.join(destino, base + ".pdf"), 2
        while os.path.exists(cand):                       # nunca sobrescreve
            cand = os.path.join(destino, f"{base} ({n}).pdf")
            n += 1
        return cand

    def _preparar(self, nomes) -> bool:
        """Gancho (antes de processar): valida opções; devolve False para cancelar."""
        return True

    def _tratar(self, caminho, nome):
        raise NotImplementedError

    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            pasta, _ = resolver_origem(self.var_entrada.get())
            if not os.path.isdir(pasta):
                self._log("❌ Pasta de entrada inválida.")
                return
            nomes = self._listar()
            if not nomes:
                self._log("⚠️ Nenhum PDF encontrado.")
                return
            if not self._preparar(nomes):
                return
            ok = falhas = 0
            for i, nome in enumerate(nomes, 1):
                if self._cancelado():
                    self._log("⏹ Cancelado.")
                    break
                self._set_status(f"Arquivo {i}/{len(nomes)}")
                self._log(f"📄 {nome}")
                try:
                    self._tratar(os.path.join(pasta, nome), nome)
                    ok += 1
                except Exception as e:
                    falhas += 1
                    self._log(f"   ❌ {e}")
            self._log(f"\n✨ Concluído — {ok} arquivo(s) processado(s)" + (f", {falhas} com erro." if falhas else "."))
        except Exception as e:
            self._log(f"❌ Erro: {e}")
        finally:
            self.btn_executar.config(state="normal")



# ── 1) NUMERAR FOLHAS ─────────────────────────────────────────────────────────
class AbaNumerarFolhas(AbaPDFLote):
    SUFIXO_PADRAO = "_numerado"
    TEXTO_BOTAO = "Numerar folhas"
    POSICOES = ["Inferior direita", "Inferior centro", "Inferior esquerda",
                "Superior direita", "Superior centro", "Superior esquerda"]
    CORES = {"Preto": (0, 0, 0), "Vermelho": (0.75, 0, 0), "Azul": (0, 0.2, 0.75)}

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_prefixo = tk.StringVar(value=config.get("prefixo", "fls. "))
        self.var_inicio = tk.IntVar(value=config.get("inicio", 1))
        self.var_total = tk.BooleanVar(value=config.get("mostrar_total", False))
        self.var_pos = tk.StringVar(value=config.get("posicao", "Inferior direita"))
        self.var_tam = tk.IntVar(value=config.get("tamanho", 11))
        self.var_cor = tk.StringVar(value=config.get("cor", "Preto"))
        self.var_margem = tk.IntVar(value=config.get("margem_mm", 10))
        self.var_fundo = tk.BooleanVar(value=config.get("fundo_branco", True))
        self.var_continuar = tk.BooleanVar(value=config.get("continuar", False))
        self.var_paginas = tk.StringVar(value=config.get("paginas", ""))
        self._contador = 1
        self._total_geral = 0
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Como numerar ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Texto antes do número:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_prefixo, width=14).grid(row=0, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Ex.: “fls. ”  →  fls. 12     (vazio = só o número)", style="Suave.TLabel").grid(
            row=0, column=2, sticky="w", **self.pad)
        ttk.Label(frm, text="Começar em:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Spinbox(frm, from_=0, to=99999, textvariable=self.var_inicio, width=8).grid(
            row=1, column=1, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Mostrar o total  (fls. 12/87)", variable=self.var_total).grid(
            row=1, column=2, sticky="w", **self.pad)
        ttk.Label(frm, text="Posição:").grid(row=2, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_pos, values=self.POSICOES, state="readonly", width=18).grid(
            row=2, column=1, sticky="w", **self.pad)
        f = ttk.Frame(frm)
        f.grid(row=2, column=2, sticky="w")
        ttk.Label(f, text="Tamanho:").pack(side="left", padx=(10, 2))
        ttk.Spinbox(f, from_=6, to=40, textvariable=self.var_tam, width=4).pack(side="left")
        ttk.Label(f, text="  Cor:").pack(side="left")
        ttk.Combobox(f, textvariable=self.var_cor, values=list(self.CORES), state="readonly", width=9).pack(side="left", padx=4)
        ttk.Label(f, text="  Margem (mm):").pack(side="left")
        ttk.Spinbox(f, from_=2, to=50, textvariable=self.var_margem, width=4).pack(side="left", padx=4)
        ttk.Checkbutton(frm, text="Fundo branco atrás do número (para ler sobre imagens escuras)",
                        variable=self.var_fundo).grid(row=3, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Continuar a numeração de um arquivo para o outro (ex.: volume único dividido em vários PDFs)",
                        variable=self.var_continuar).grid(row=4, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Label(frm, text="Numerar só as páginas:").grid(row=5, column=0, sticky="w", **self.pad)
        e = ttk.Entry(frm, textvariable=self.var_paginas, width=24)
        e.grid(row=5, column=1, sticky="w", **self.pad)
        self._tooltip(e, "Vazio = todas.  Ex.:  2-   (da 2ª até o fim)  ·  1, 3-5  ·  -1 (só a última).")
        ttk.Label(frm, text="Vazio = todas  ·  Ex.: 2-  ·  1, 3-5", style="Suave.TLabel").grid(
            row=5, column=2, sticky="w", **self.pad)
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"prefixo": self.var_prefixo.get(), "inicio": self.var_inicio.get(),
                  "mostrar_total": self.var_total.get(), "posicao": self.var_pos.get(),
                  "tamanho": self.var_tam.get(), "cor": self.var_cor.get(), "margem_mm": self.var_margem.get(),
                  "fundo_branco": self.var_fundo.get(), "continuar": self.var_continuar.get(),
                  "paginas": self.var_paginas.get()})
        return d

    def _preparar(self, nomes):
        try:
            self._contador = int(self.var_inicio.get())
        except Exception:
            self._log("❌ O número inicial é inválido.")
            return False
        self._total_geral = 0
        if self.var_continuar.get() and self.var_total.get():
            pasta, _ = resolver_origem(self.var_entrada.get())
            for n in nomes:
                with fitz.open(os.path.join(pasta, n)) as d:
                    self._total_geral += len(d)
        return True

    def _tratar(self, caminho, nome):
        with fitz.open(caminho) as doc:
            total = len(doc)
            texto_paginas = self.var_paginas.get().strip()
            alvo = (interpretar_paginas(texto_paginas, total)
                    if texto_paginas else set(range(total)))
            continuar = self.var_continuar.get()
            n = self._contador if continuar else int(self.var_inicio.get())
            total_txt = (self._total_geral + int(self.var_inicio.get()) - 1) if continuar else (n + len(alvo) - 1)
            tam = max(6, int(self.var_tam.get()))
            cor = self.CORES.get(self.var_cor.get(), (0, 0, 0))
            margem = max(2, int(self.var_margem.get())) * 72 / 25.4
            pos = self.var_pos.get()
            primeiro = n
            for i, page in enumerate(doc):
                if i not in alvo:
                    continue
                txt = f"{self.var_prefixo.get()}{n}" + (f"/{total_txt}" if self.var_total.get() else "")
                larg = fitz.get_text_length(_texto_latin1(txt), fontname="helv", fontsize=tam)
                r = page.rect
                if "esquerda" in pos:
                    x = r.x0 + margem
                elif "centro" in pos:
                    x = (r.x0 + r.x1 - larg) / 2
                else:
                    x = r.x1 - margem - larg
                y = (r.y1 - margem) if pos.startswith("Inferior") else (r.y0 + margem + tam)
                if self.var_fundo.get():
                    caixa = fitz.Rect(x - 3, y - tam, x + larg + 3, y + tam * 0.3) * page.derotation_matrix
                    caixa.normalize()
                    page.draw_rect(caixa, color=None, fill=(1, 1, 1), overlay=True)
                inserir_texto_visual(page, x, y, txt, tam, cor)
                n += 1
            if continuar:
                self._contador = n
            saida = self._caminho_saida(nome)
            doc.save(saida, garbage=4, deflate=True)
        self._log(f"   ✓ {len(alvo)} página(s) numerada(s) (de {primeiro} a {n - 1})  →  {os.path.basename(saida)}")



# ── 2) REDUZIR E DIVIDIR POR MB ───────────────────────────────────────────────
class AbaReduzirDividir(AbaPDFLote):
    SUFIXO_PADRAO = "_reduzido"
    TEXTO_BOTAO = "Reduzir / Dividir"
    NIVEIS = {
        "Só limpar (não mexe nas imagens)": None,
        "Mínima (qualidade quase igual)": (200, 85, 0),
        "Média (bom para protocolo)": (150, 70, 1),
        "Extrema (arquivo bem pequeno)": (96, 35, 2),
    }
    _NOMES_ANTIGOS = {"Leve (qualidade quase igual)": "Mínima (qualidade quase igual)",
                      "Forte (arquivo bem pequeno)": "Extrema (arquivo bem pequeno)"}

    def __init__(self, parent, config):
        super().__init__(parent, config)
        _nivel_cfg = config.get("nivel", "Média (bom para protocolo)")
        self.var_nivel = tk.StringVar(value=self._NOMES_ANTIGOS.get(_nivel_cfg, _nivel_cfg))
        self.var_max_mb = tk.DoubleVar(value=config.get("max_mb", 0))
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Tamanho do arquivo ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Reduzir imagens:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_nivel, values=list(self.NIVEIS), state="readonly", width=34).grid(
            row=0, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Dividir em partes de até (MB):").grid(row=1, column=0, sticky="w", **self.pad)
        f = ttk.Frame(frm)
        f.grid(row=1, column=1, sticky="w")
        sb = ttk.Spinbox(f, from_=0, to=500, increment=0.5, textvariable=self.var_max_mb, width=8)
        sb.pack(side="left", padx=10)
        ttk.Label(f, text="0 = não dividir.  Ex.: 5 → partes de no máximo 5 MB (limite comum de tribunais).",
                  style="Suave.TLabel").pack(side="left")
        self._tooltip(sb, "Se, depois de reduzir, o arquivo ainda passar desse tamanho, ele é cortado em partes\n"
                          "(_parte1, _parte2…) com o maior número de páginas que couber em cada uma.\n"
                          "Uma única página maior que o limite fica sozinha numa parte (e é avisada).")
        ttk.Label(frm, text="Se o resultado ficar MAIOR que o original, o programa grava o original sem mudanças.",
                  style="Suave.TLabel").grid(row=2, column=1, sticky="w", padx=10, pady=(0, 6))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"nivel": self.var_nivel.get(), "max_mb": self.var_max_mb.get()})
        return d

    @staticmethod
    def _mb(n):
        return f"{n / 1048576:.2f} MB"

    def _tratar(self, caminho, nome):
        original = open(caminho, "rb").read()
        nivel = self.NIVEIS.get(self.var_nivel.get())
        with fitz.open(caminho) as doc:
            if nivel and hasattr(doc, "rewrite_images"):
                try:
                    aplicar_compressao(doc, *nivel)
                except Exception as e:
                    self._log(f"   ⚠ Não consegui reduzir as imagens ({e}); só limpando o arquivo.")
            elif nivel:
                self._log("   ⚠ Esta versão do PyMuPDF não reduz imagens; só limpando o arquivo (atualize com: pip install -U pymupdf).")
            dados = doc.tobytes(garbage=4, deflate=True, deflate_images=True, deflate_fonts=True)
        if len(dados) >= len(original):
            dados = original
            self._log("   ℹ Não ficou menor — mantive o conteúdo original.")
        self._log(f"   {self._mb(len(original))}  →  {self._mb(len(dados))}")
        try:
            limite = float(self.var_max_mb.get())
        except Exception:
            limite = 0
        if limite <= 0 or len(dados) <= limite * 1048576:
            saida = self._caminho_saida(nome)
            with open(saida, "wb") as f:
                f.write(dados)
            self._log(f"   ✓ {os.path.basename(saida)}")
            return
        partes = self._dividir(dados, int(limite * 1048576))
        for k, (bruto, p_ini, p_fim) in enumerate(partes, 1):
            saida = self._caminho_saida(nome, extra=f"_parte{k}")
            with open(saida, "wb") as f:
                f.write(bruto)
            self._log(f"   ✓ {os.path.basename(saida)}  (págs. {p_ini + 1}–{p_fim + 1}, {self._mb(len(bruto))})")

    def _dividir(self, dados, max_bytes):
        src = fitz.open("pdf", dados)
        n = len(src)
        estimativa = max(1, int(n * max_bytes / max(1, len(dados))))
        partes, ini = [], 0

        def pedaco(fim):
            d = fitz.open()
            d.insert_pdf(src, from_page=ini, to_page=fim)
            b = d.tobytes(garbage=4, deflate=True)
            d.close()
            return b

        while ini < n:
            if self._cancelado():
                break
            melhor = pedaco(ini)
            if len(melhor) > max_bytes:
                self._log(f"   ⚠ A página {ini + 1} sozinha tem {self._mb(len(melhor))} (acima do limite).")
                partes.append((melhor, ini, ini))
                ini += 1
                continue
            lo, hi = ini, min(n - 1, ini + estimativa * 2)
            while lo < hi:
                mid = (lo + hi + 1) // 2
                b = pedaco(mid)
                if len(b) <= max_bytes:
                    lo, melhor = mid, b
                else:
                    hi = mid - 1
            if lo == min(n - 1, ini + estimativa * 2) and lo < n - 1:      # ainda coube tudo: segue ampliando
                while lo < n - 1:
                    b = pedaco(lo + 1)
                    if len(b) > max_bytes:
                        break
                    lo, melhor = lo + 1, b
            partes.append((melhor, ini, lo))
            ini = lo + 1
        src.close()
        return partes



# ── 3) OCR PESQUISÁVEL ────────────────────────────────────────────────────────
class AbaOcrPesquisavel(AbaPDFLote):
    SUFIXO_PADRAO = "_pesquisavel"
    TEXTO_BOTAO = "Tornar pesquisável (OCR)"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_dpi = tk.IntVar(value=config.get("dpi", 200))
        self.var_lang = tk.StringVar(value=config.get("idioma", "por"))
        self.var_so_sem_texto = tk.BooleanVar(value=config.get("so_sem_texto", True))
        self.var_conf = tk.IntVar(value=config.get("confianca", 40))
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" OCR ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Idioma:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_lang, values=["por", "por+eng", "eng"], state="readonly",
                     width=10).grid(row=0, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Qualidade (DPI):").grid(row=1, column=0, sticky="w", **self.pad)
        f = ttk.Frame(frm)
        f.grid(row=1, column=1, sticky="w")
        ttk.Spinbox(f, from_=100, to=400, increment=50, textvariable=self.var_dpi, width=6).pack(side="left", padx=10)
        ttk.Label(f, text="200 é bom; 300 lê letras pequenas, mas demora mais.", style="Suave.TLabel").pack(side="left")
        ttk.Checkbutton(frm, text="Só nas páginas SEM texto (páginas que já têm texto ficam como estão)",
                        variable=self.var_so_sem_texto).grid(row=2, column=0, columnspan=2, sticky="w", **self.pad)
        ttk.Label(frm, text="A imagem da página não muda: o programa só acrescenta uma camada de texto invisível,\n"
                            "para a pesquisa (Ctrl+F) e a seleção/cópia funcionarem.",
                  style="Suave.TLabel").grid(row=3, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 6))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"dpi": self.var_dpi.get(), "idioma": self.var_lang.get(), "so_sem_texto": self.var_so_sem_texto.get(),
                  "confianca": self.var_conf.get()})
        return d

    def _preparar(self, nomes):
        if not _tesseract_ok():
            self._log("❌ Tesseract OCR não encontrado. Instale-o (pasta “ferramentas” do pacote) e tente de novo.")
            return False
        return True

    def _tratar(self, caminho, nome):
        dpi = max(100, min(400, int(self.var_dpi.get())))
        escala = 72.0 / dpi
        minimo = max(0, min(95, int(self.var_conf.get())))
        feitas = palavras_total = 0
        with fitz.open(caminho) as doc:
            for i, page in enumerate(doc):
                if self._cancelado():
                    return
                util = len(re.sub(r"\W+", "", page.get_text() or ""))
                if self.var_so_sem_texto.get() and util >= 20:
                    continue
                self._set_status(f"{nome}: página {i + 1}/{len(doc)}")
                pix = page.get_pixmap(dpi=dpi)
                img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                dados = pytesseract.image_to_data(img, lang=self.var_lang.get(), output_type=_TessOutput.DICT)
                n_pag = 0
                for k, palavra in enumerate(dados["text"]):
                    palavra = (palavra or "").strip()
                    try:
                        conf = float(dados["conf"][k])
                    except Exception:
                        conf = -1
                    if not palavra or conf < minimo:
                        continue
                    x, y = dados["left"][k] * escala, dados["top"][k] * escala
                    w, h = dados["width"][k] * escala, dados["height"][k] * escala
                    tam = max(4.0, h * 0.9)
                    natural = fitz.get_text_length(_texto_latin1(palavra), fontname="helv", fontsize=tam)
                    if natural > w > 0:
                        tam = max(3.0, tam * w / natural)
                    inserir_texto_visual(page, x, y + h * 0.8, palavra, tam, invisivel=True)
                    n_pag += 1
                palavras_total += n_pag
                feitas += 1
            if not feitas:
                self._log("   ℹ Nada a fazer: todas as páginas já têm texto.")
                return
            saida = self._caminho_saida(nome)
            doc.save(saida, garbage=4, deflate=True)
        self._log(f"   ✓ {feitas} página(s) lidas, {palavras_total} palavra(s)  →  {os.path.basename(saida)}")



# ── 4) ENDIREITAR E GIRAR AUTOMÁTICO ──────────────────────────────────────────
class AbaEndireitarGirar(AbaPDFLote):
    SUFIXO_PADRAO = "_endireitado"
    TEXTO_BOTAO = "Endireitar / Girar"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_girar = tk.BooleanVar(value=config.get("girar_auto", True))
        self.var_endireitar = tk.BooleanVar(value=config.get("endireitar", True))
        self.var_so_scan = tk.BooleanVar(value=config.get("so_scan", True))
        self.var_dpi = tk.IntVar(value=config.get("dpi", 150))
        self.var_max = tk.DoubleVar(value=config.get("angulo_max", 8.0))
        self._osd_avisado = False
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Correções automáticas ")
        frm.pack(fill="x", **self.pad)
        ttk.Checkbutton(frm, text="Girar a página para a posição certa (de cabeça para baixo ou de lado) — detecta pelo texto (OCR)",
                        variable=self.var_girar).grid(row=0, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Endireitar páginas levemente tortas (escaneadas inclinadas)",
                        variable=self.var_endireitar).grid(row=1, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Endireitar só páginas escaneadas (páginas com texto digital não são refeitas)",
                        variable=self.var_so_scan).grid(row=2, column=0, columnspan=3, sticky="w", padx=30, pady=2)
        f = ttk.Frame(frm)
        f.grid(row=3, column=0, columnspan=3, sticky="w", padx=10, pady=4)
        ttk.Label(f, text="Inclinação máxima a corrigir:").pack(side="left")
        ttk.Spinbox(f, from_=1, to=20, increment=1, textvariable=self.var_max, width=5).pack(side="left", padx=6)
        ttk.Label(f, text="graus     Análise (DPI):").pack(side="left")
        ttk.Spinbox(f, from_=100, to=300, increment=50, textvariable=self.var_dpi, width=5).pack(side="left", padx=6)
        ttk.Label(frm, text="Girar só mexe na orientação da página (sem perder qualidade). Endireitar refaz a imagem\n"
                            "da página escaneada (JPEG) com a inclinação corrigida.",
                  style="Suave.TLabel").grid(row=4, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 6))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"girar_auto": self.var_girar.get(), "endireitar": self.var_endireitar.get(),
                  "so_scan": self.var_so_scan.get(), "dpi": self.var_dpi.get(), "angulo_max": self.var_max.get()})
        return d

    def _preparar(self, nomes):
        if not (self.var_girar.get() or self.var_endireitar.get()):
            self._log("❌ Marque ao menos uma correção.")
            return False
        if self.var_girar.get() and not _tesseract_ok():
            self._log("❌ Tesseract OCR não encontrado (necessário para detectar a orientação).")
            return False
        self._osd_avisado = False
        return True

    def _orientacao(self, img):
        """Graus (0/90/180/270, sentido horário) que faltam para a página ficar em pé; 0 se não souber."""
        try:
            miniatura = img.copy()
            miniatura.thumbnail((1600, 1600))
            osd = pytesseract.image_to_osd(miniatura, output_type=_TessOutput.DICT)
            if float(osd.get("orientation_conf", 0)) < 1.5:
                return 0
            return int(osd.get("rotate", 0)) % 360
        except Exception as e:
            if not self._osd_avisado and "osd" in str(e).lower() and "traineddata" in str(e).lower():
                self._log("   ⚠ Falta o arquivo osd.traineddata do Tesseract: a detecção de orientação não funciona.")
                self._osd_avisado = True
            return 0

    @staticmethod
    def angulo_inclinacao(img, maximo=8.0):
        """Ângulo (graus, anti-horário, como o PIL.rotate) que deixa as linhas de texto na horizontal; 0 se incerto."""
        import numpy as np
        im = img.convert("L")
        im.thumbnail((900, 900))
        tinta = im.point(lambda v: 255 if v < 150 else 0)
        if np.asarray(tinta).mean() < 1.0:                      # quase sem tinta (página em branco)
            return 0.0

        def pontuacao(theta):
            r = tinta.rotate(theta, resample=Image.NEAREST, fillcolor=0)
            return float(np.var(np.asarray(r, dtype=np.float32).sum(axis=1)))

        base = pontuacao(0.0)
        melhor, melhor_v = 0.0, base
        t = -maximo
        while t <= maximo + 1e-9:
            v = pontuacao(t)
            if v > melhor_v:
                melhor, melhor_v = t, v
            t += 1.0
        t = melhor - 1.0
        while t <= melhor + 1.0 + 1e-9:
            v = pontuacao(t)
            if v > melhor_v:
                melhor_v, melhor = v, t
            t += 0.1
        if melhor_v < base * 1.03:                              # sem ganho claro: não mexe
            return 0.0
        return round(melhor, 1)

    def _tratar(self, caminho, nome):
        import io as _io
        dpi = max(100, min(300, int(self.var_dpi.get())))
        maximo = max(1.0, float(self.var_max.get()))
        giradas = endireitadas = 0
        with fitz.open(caminho) as doc:
            for i in range(len(doc)):
                if self._cancelado():
                    return
                page = doc[i]
                self._set_status(f"{nome}: página {i + 1}/{len(doc)}")
                pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
                img = Image.frombytes("L", (pix.width, pix.height), pix.samples)
                if self.var_girar.get():
                    g = self._orientacao(img)
                    if g:
                        page.set_rotation((page.rotation + g) % 360)
                        img = img.rotate(-g, expand=True)       # PIL gira no sentido anti-horário
                        giradas += 1
                        self._log(f"   ↻ página {i + 1}: girada {g}°")
                if self.var_endireitar.get():
                    if self.var_so_scan.get() and len(re.sub(r"\W+", "", page.get_text() or "")) >= 20:
                        continue
                    ang = self.angulo_inclinacao(img, maximo)
                    if abs(ang) >= 0.3:
                        cor = page.get_pixmap(dpi=200)
                        im = Image.frombytes("RGB", (cor.width, cor.height), cor.samples)
                        im = im.rotate(ang, resample=Image.BICUBIC, fillcolor=(255, 255, 255))
                        buf = _io.BytesIO()
                        im.save(buf, "JPEG", quality=85)
                        nova = doc.new_page(pno=i, width=page.rect.width, height=page.rect.height)
                        nova.insert_image(nova.rect, stream=buf.getvalue())
                        doc.delete_page(i + 1)
                        endireitadas += 1
                        self._log(f"   ⟲ página {i + 1}: endireitada ({ang:+.1f}°)")
            if not (giradas or endireitadas):
                self._log("   ℹ Nenhuma página precisou de correção.")
                return
            saida = self._caminho_saida(nome)
            doc.save(saida, garbage=4, deflate=True)
        self._log(f"   ✓ {giradas} girada(s), {endireitadas} endireitada(s)  →  {os.path.basename(saida)}")



# ── 5) PÁGINAS POR FOLHA / AJUSTAR PARA A4 ────────────────────────────────────
class AbaLayoutFolha(AbaPDFLote):
    SUFIXO_PADRAO = "_layout"
    TEXTO_BOTAO = "Aplicar layout"
    MODOS = ["2 páginas por folha", "4 páginas por folha", "Ajustar todas as páginas para o tamanho da folha"]
    FOLHAS = {"A4": "a4", "A3": "a3", "Carta": "letter", "Ofício": "legal"}

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_modo = tk.StringVar(value=config.get("modo", self.MODOS[0]))
        self.var_folha = tk.StringVar(value=config.get("folha", "A4"))
        self.var_gap = tk.IntVar(value=config.get("espaco_mm", 5))
        self.var_nao_ampliar = tk.BooleanVar(value=config.get("nao_ampliar", True))
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Layout ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="O que fazer:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_modo, values=self.MODOS, state="readonly", width=48).grid(
            row=0, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Tamanho da folha:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_folha, values=list(self.FOLHAS), state="readonly", width=10).grid(
            row=1, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Espaço/margem (mm):").grid(row=2, column=0, sticky="w", **self.pad)
        ttk.Spinbox(frm, from_=0, to=30, textvariable=self.var_gap, width=6).grid(row=2, column=1, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Ao ajustar, não AMPLIAR páginas menores que a folha (só reduz as maiores, como A3 → A4)",
                        variable=self.var_nao_ampliar).grid(row=3, column=0, columnspan=2, sticky="w", **self.pad)
        ttk.Label(frm, text="2 por folha: folha na horizontal, lado a lado.  4 por folha: folha na vertical, 2 × 2.\n"
                            "Ajustar: cada página vira uma folha do tamanho escolhido (na horizontal se ela for horizontal).",
                  style="Suave.TLabel").grid(row=4, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 6))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"modo": self.var_modo.get(), "folha": self.var_folha.get(), "espaco_mm": self.var_gap.get(),
                  "nao_ampliar": self.var_nao_ampliar.get()})
        return d

    def _tratar(self, caminho, nome):
        larg, alt = fitz.paper_size(self.FOLHAS.get(self.var_folha.get(), "a4"))
        gap = max(0, int(self.var_gap.get())) * 72 / 25.4
        modo = self.var_modo.get()
        with fitz.open(caminho) as src:
            saida_doc = fitz.open()
            if modo.startswith("Ajustar"):
                for i, page in enumerate(src):
                    pw, ph = page.rect.width, page.rect.height
                    W, H = (alt, larg) if pw > ph else (larg, alt)
                    nova = saida_doc.new_page(width=W, height=H)
                    esc = min((W - 2 * gap) / pw, (H - 2 * gap) / ph)
                    if self.var_nao_ampliar.get():
                        esc = min(esc, 1.0)
                    w2, h2 = pw * esc, ph * esc
                    x, y = (W - w2) / 2, (H - h2) / 2
                    nova.show_pdf_page(fitz.Rect(x, y, x + w2, y + h2), src, i)
            else:
                por_folha = 2 if modo.startswith("2") else 4
                W, H = (alt, larg) if por_folha == 2 else (larg, alt)
                colunas, linhas = (2, 1) if por_folha == 2 else (2, 2)
                cw, ch = (W - gap * (colunas + 1)) / colunas, (H - gap * (linhas + 1)) / linhas
                for ini in range(0, len(src), por_folha):
                    nova = saida_doc.new_page(width=W, height=H)
                    for k in range(por_folha):
                        idx = ini + k
                        if idx >= len(src):
                            break
                        col, lin = k % colunas, k // colunas
                        celula = fitz.Rect(gap + col * (cw + gap), gap + lin * (ch + gap),
                                           gap + col * (cw + gap) + cw, gap + lin * (ch + gap) + ch)
                        nova.show_pdf_page(celula, src, idx, keep_proportion=True)
            saida = self._caminho_saida(nome)
            saida_doc.save(saida, garbage=4, deflate=True)
            n_out, n_in = len(saida_doc), len(src)
            saida_doc.close()
        self._log(f"   ✓ {n_in} → {n_out} página(s)  →  {os.path.basename(saida)}")


# ── 6) NUMERAÇÃO BATES ────────────────────────────────────────────────────────
class AbaBates(AbaPDFLote):
    SUFIXO_PADRAO = "_bates"
    TEXTO_BOTAO = "Aplicar numeração Bates"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_prefixo = tk.StringVar(value=config.get("prefixo", "PROC-"))
        self.var_sufixo_b = tk.StringVar(value=config.get("sufixo_bates", ""))
        self.var_digitos = tk.IntVar(value=config.get("digitos", 6))
        self.var_inicio = tk.IntVar(value=config.get("inicio", 1))
        self.var_continuar = tk.BooleanVar(value=config.get("continuar", True))
        self.var_pos = tk.StringVar(value=config.get("posicao", "Inferior direita"))
        self.var_tam = tk.IntVar(value=config.get("tamanho", 10))
        self.var_cor = tk.StringVar(value=config.get("cor", "Preto"))
        self.var_margem = tk.IntVar(value=config.get("margem_mm", 8))
        self.var_fundo = tk.BooleanVar(value=config.get("fundo_branco", True))
        self.var_paginas = tk.StringVar(value=config.get("paginas", ""))
        self._contador = 1
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Numeração Bates (um identificador único em cada página) ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Prefixo:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_prefixo, width=16).grid(row=0, column=1, sticky="w", **self.pad)
        f = ttk.Frame(frm)
        f.grid(row=0, column=2, sticky="w")
        ttk.Label(f, text="Sufixo:").pack(side="left", padx=(10, 2))
        ttk.Entry(f, textvariable=self.var_sufixo_b, width=10).pack(side="left")
        ttk.Label(f, text="  Dígitos:").pack(side="left")
        ttk.Spinbox(f, from_=1, to=12, textvariable=self.var_digitos, width=4).pack(side="left", padx=4)
        ttk.Label(f, text="  Começar em:").pack(side="left")
        ttk.Spinbox(f, from_=0, to=99999999, textvariable=self.var_inicio, width=9).pack(side="left", padx=4)
        self.lbl_exemplo = ttk.Label(frm, text="", style="Suave.TLabel")
        self.lbl_exemplo.grid(row=1, column=0, columnspan=3, sticky="w", padx=10)
        for v in (self.var_prefixo, self.var_sufixo_b, self.var_digitos, self.var_inicio):
            v.trace_add("write", lambda *_: self._atualizar_exemplo())
        ttk.Checkbutton(frm, text="Continuar a numeração de um arquivo para o outro (o conjunto inteiro tem uma só sequência)",
                        variable=self.var_continuar).grid(row=2, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Label(frm, text="Posição:").grid(row=3, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_pos, values=X.POSICOES, state="readonly", width=18).grid(
            row=3, column=1, sticky="w", **self.pad)
        g = ttk.Frame(frm)
        g.grid(row=3, column=2, sticky="w")
        ttk.Label(g, text="Tamanho:").pack(side="left", padx=(10, 2))
        ttk.Spinbox(g, from_=6, to=40, textvariable=self.var_tam, width=4).pack(side="left")
        ttk.Label(g, text="  Cor:").pack(side="left")
        ttk.Combobox(g, textvariable=self.var_cor, values=list(X.CORES), state="readonly", width=9).pack(side="left", padx=4)
        ttk.Label(g, text="  Margem (mm):").pack(side="left")
        ttk.Spinbox(g, from_=2, to=50, textvariable=self.var_margem, width=4).pack(side="left", padx=4)
        ttk.Checkbutton(frm, text="Fundo branco atrás do número (para ler sobre imagens escuras)",
                        variable=self.var_fundo).grid(row=4, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Label(frm, text="Numerar só as páginas:").grid(row=5, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_paginas, width=24).grid(row=5, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Vazio = todas  ·  Ex.: 2-  ·  1, 3-5", style="Suave.TLabel").grid(row=5, column=2, sticky="w", **self.pad)
        self._atualizar_exemplo()
        self._botao_e_log()

    def _atualizar_exemplo(self):
        try:
            a = int(self.var_inicio.get())
            self.lbl_exemplo.config(text="Exemplo:  " + X.texto_bates(a, self.var_prefixo.get(), self.var_sufixo_b.get(), self.var_digitos.get())
                                    + "   ,   " + X.texto_bates(a + 1, self.var_prefixo.get(), self.var_sufixo_b.get(), self.var_digitos.get()) + "  …")
        except Exception:
            self.lbl_exemplo.config(text="")

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"prefixo": self.var_prefixo.get(), "sufixo_bates": self.var_sufixo_b.get(), "digitos": self.var_digitos.get(),
                  "inicio": self.var_inicio.get(), "continuar": self.var_continuar.get(), "posicao": self.var_pos.get(),
                  "tamanho": self.var_tam.get(), "cor": self.var_cor.get(), "margem_mm": self.var_margem.get(),
                  "fundo_branco": self.var_fundo.get(), "paginas": self.var_paginas.get()})
        return d

    def _preparar(self, nomes):
        try:
            self._contador = int(self.var_inicio.get())
            int(self.var_digitos.get())
        except Exception:
            self._log("❌ O número inicial ou a quantidade de dígitos é inválido.")
            return False
        return True

    def _tratar(self, caminho, nome):
        with fitz.open(caminho) as doc:
            texto = self.var_paginas.get().strip()
            alvo = interpretar_paginas(texto, len(doc)) if texto else None
            ini = self._contador if self.var_continuar.get() else int(self.var_inicio.get())
            prox = X.numerar_bates(doc, ini, self.var_prefixo.get(), self.var_sufixo_b.get(), int(self.var_digitos.get()),
                                   self.var_pos.get(), max(6, int(self.var_tam.get())), X.CORES.get(self.var_cor.get(), (0, 0, 0)),
                                   int(self.var_margem.get()), self.var_fundo.get(), alvo)
            if self.var_continuar.get():
                self._contador = prox
            saida = self._caminho_saida(nome)
            doc.save(saida, garbage=4, deflate=True)
        self._log(f"   ✓ {X.texto_bates(ini, self.var_prefixo.get(), self.var_sufixo_b.get(), int(self.var_digitos.get()))} a "
                  f"{X.texto_bates(prox - 1, self.var_prefixo.get(), self.var_sufixo_b.get(), int(self.var_digitos.get()))}  →  {os.path.basename(saida)}")


# ── 7) CARIMBO, MARCA D'ÁGUA E PAPEL TIMBRADO ─────────────────────────────────
class AbaCarimbo(AbaPDFLote):
    SUFIXO_PADRAO = "_carimbado"
    TEXTO_BOTAO = "Aplicar"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_texto = tk.StringVar(value=config.get("texto", ""))
        self.var_pos = tk.StringVar(value=config.get("posicao", "Centro"))
        self.var_tam = tk.IntVar(value=config.get("tamanho", 48))
        self.var_cor = tk.StringVar(value=config.get("cor", "Vermelho"))
        self.var_opac = tk.IntVar(value=config.get("opacidade", 30))
        self.var_ang = tk.IntVar(value=config.get("angulo", 45))
        self.var_paginas = tk.StringVar(value=config.get("paginas", ""))
        self.var_timbre = tk.StringVar(value=config.get("timbre", ""))
        self.var_atras = tk.StringVar(value=config.get("timbre_modo", "Por trás do conteúdo"))
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Carimbo / marca d'água de texto (deixe o texto vazio para não aplicar) ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Texto:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_texto, width=44).grid(row=0, column=1, columnspan=2, sticky="ew", **self.pad)
        ttk.Label(frm, text="Ex.: CÓPIA  ·  Protocolado em {data}  ·  {arquivo} — fls. {pagina}/{total}   ({data} {hora} {arquivo} {pagina} {total})",
                  style="Suave.TLabel").grid(row=1, column=1, columnspan=2, sticky="w", padx=10)
        ttk.Label(frm, text="Posição:").grid(row=2, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_pos, values=X.POSICOES, state="readonly", width=18).grid(row=2, column=1, sticky="w", **self.pad)
        g = ttk.Frame(frm)
        g.grid(row=2, column=2, sticky="w")
        ttk.Label(g, text="Tamanho:").pack(side="left", padx=(10, 2))
        ttk.Spinbox(g, from_=6, to=200, textvariable=self.var_tam, width=5).pack(side="left")
        ttk.Label(g, text="  Cor:").pack(side="left")
        ttk.Combobox(g, textvariable=self.var_cor, values=list(X.CORES), state="readonly", width=9).pack(side="left", padx=4)
        ttk.Label(g, text="  Opacidade (%):").pack(side="left")
        ttk.Spinbox(g, from_=5, to=100, textvariable=self.var_opac, width=4).pack(side="left", padx=4)
        ttk.Label(g, text="  Ângulo (°):").pack(side="left")
        ttk.Spinbox(g, from_=-90, to=90, textvariable=self.var_ang, width=4).pack(side="left", padx=4)
        ttk.Label(frm, text="Só nas páginas:").grid(row=3, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_paginas, width=24).grid(row=3, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Vazio = todas  ·  Ex.: 1  ·  2-  ·  1, 3-5     (marca d'água: posição Centro, ângulo 45, opacidade 30)",
                  style="Suave.TLabel").grid(row=3, column=2, sticky="w", **self.pad)
        frm.columnconfigure(2, weight=1)

        t2 = ttk.LabelFrame(self._conteudo, text=" Papel timbrado (um PDF com o timbre, aplicado a todas as páginas; deixe vazio para não aplicar) ")
        t2.pack(fill="x", **self.pad)
        ttk.Label(t2, text="PDF do timbre:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(t2, textvariable=self.var_timbre, width=56).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(t2, text="…", width=3, command=lambda: self.var_timbre.set(
            filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")]) or self.var_timbre.get())).grid(row=0, column=2, **self.pad)
        ttk.Label(t2, text="Como colocar:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Combobox(t2, textvariable=self.var_atras, values=["Por trás do conteúdo", "Por cima do conteúdo"], state="readonly",
                     width=24).grid(row=1, column=1, sticky="w", **self.pad)
        ttk.Label(t2, text="Por trás só aparece onde a página é transparente; em páginas escaneadas (imagem cheia) use “por cima”.",
                  style="Suave.TLabel").grid(row=2, column=1, sticky="w", padx=10, pady=(0, 6))
        t2.columnconfigure(1, weight=1)
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"texto": self.var_texto.get(), "posicao": self.var_pos.get(), "tamanho": self.var_tam.get(), "cor": self.var_cor.get(),
                  "opacidade": self.var_opac.get(), "angulo": self.var_ang.get(), "paginas": self.var_paginas.get(),
                  "timbre": self.var_timbre.get(), "timbre_modo": self.var_atras.get()})
        return d

    def _preparar(self, nomes):
        if not self.var_texto.get().strip() and not self.var_timbre.get().strip():
            self._log("⚠️ Escreva o texto do carimbo e/ou escolha o PDF do timbre.")
            return False
        t = self.var_timbre.get().strip()
        if t and not os.path.isfile(t):
            self._log("❌ O PDF do timbre não foi encontrado.")
            return False
        return True

    def _tratar(self, caminho, nome):
        with fitz.open(caminho) as doc:
            texto = self.var_paginas.get().strip()
            alvo = interpretar_paginas(texto, len(doc)) if texto else None
            feito = []
            if self.var_timbre.get().strip():
                X.aplicar_timbre(doc, self.var_timbre.get().strip(), self.var_atras.get().startswith("Por trás"), alvo)
                feito.append("timbre")
            if self.var_texto.get().strip():
                X.aplicar_carimbo(doc, self.var_texto.get(), self.var_pos.get(), int(self.var_tam.get()),
                                  X.CORES.get(self.var_cor.get(), (0.75, 0, 0)), max(0.05, min(1.0, int(self.var_opac.get()) / 100)),
                                  int(self.var_ang.get()), 10, alvo, nome)
                feito.append("carimbo")
            saida = self._caminho_saida(nome)
            doc.save(saida, garbage=4, deflate=True)
        self._log(f"   ✓ {' + '.join(feito)} aplicado(s)  →  {os.path.basename(saida)}")


# ── 8) HIGIENIZAR ─────────────────────────────────────────────────────────────
class AbaHigienizar(AbaPDFLote):
    SUFIXO_PADRAO = "_limpo"
    TEXTO_BOTAO = "Higienizar (gravar cópia limpa)"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_meta = tk.BooleanVar(value=config.get("metadados", True))
        self.var_coment = tk.BooleanVar(value=config.get("comentarios", True))
        self.var_anexos = tk.BooleanVar(value=config.get("anexos", True))
        self.var_js = tk.BooleanVar(value=config.get("javascript", True))
        self.var_marc = tk.BooleanVar(value=config.get("marcadores", False))
        self.var_links = tk.BooleanVar(value=config.get("links", False))
        self.var_campos = tk.BooleanVar(value=config.get("campos", False))
        self._so_analisar = False
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" O que tirar do PDF antes de enviar (o texto e as imagens das páginas não mudam) ")
        frm.pack(fill="x", **self.pad)
        itens = [(self.var_meta, "Metadados: autor, título, programa usado, datas, histórico de edição (XMP)"),
                 (self.var_coment, "Comentários e marcações (notas, realces, carimbos, desenhos)"),
                 (self.var_anexos, "Arquivos anexados dentro do PDF"),
                 (self.var_js, "JavaScript e ações automáticas"),
                 (self.var_marc, "Marcadores (o painel lateral de capítulos)"),
                 (self.var_links, "Links (para endereços da internet e para outras páginas)"),
                 (self.var_campos, "Esvaziar os campos de formulário preenchidos")]
        for i, (v, txt) in enumerate(itens):
            ttk.Checkbutton(frm, text=txt, variable=v).grid(row=i, column=0, sticky="w", **self.pad)
        ttk.Label(frm, text="“Só analisar” mostra o que cada PDF carrega, sem gravar nada. A camada de texto do OCR é sempre preservada.",
                  style="Suave.TLabel").grid(row=len(itens), column=0, sticky="w", padx=10, pady=(0, 6))
        self.btn_analisar = ttk.Button(self._conteudo, text="🔍 Só analisar (não grava)", command=self._analisar)
        self.btn_analisar.pack(pady=(6, 0))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"metadados": self.var_meta.get(), "comentarios": self.var_coment.get(), "anexos": self.var_anexos.get(),
                  "javascript": self.var_js.get(), "marcadores": self.var_marc.get(), "links": self.var_links.get(),
                  "campos": self.var_campos.get()})
        return d

    def _analisar(self):
        self._so_analisar = True
        self._iniciar_thread()

    def _processar(self):
        try:
            super()._processar()
        finally:
            self._so_analisar = False

    def _tratar(self, caminho, nome):
        if self._so_analisar:
            with fitz.open(caminho) as d:
                linhas = X.resumo_inspecao(X.inspecionar(d))
            self._log("   " + ("; ".join(linhas) if linhas else "nada escondido encontrado"))
            return
        rel = X.higienizar(caminho, self._caminho_saida(nome), self.var_meta.get(), self.var_coment.get(), self.var_anexos.get(),
                           self.var_js.get(), self.var_marc.get(), self.var_links.get(), self.var_campos.get())
        antes = X.resumo_inspecao(rel["antes"])
        self._log("   ✓ tirado: " + ("; ".join(antes) if antes else "nada escondido (cópia limpa gravada mesmo assim)"))
