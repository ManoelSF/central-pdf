# -*- coding: utf-8 -*-
"""Ferramentas de RENOMEAR/IDENTIFICAR: pelo conteúdo (OCR), corrigir nomes, sufixos, trocar sufixo, listar códigos e nomes, buscar nome."""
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
from modulos_central.nucleo import caminhos
from tema_central import esc
from modulos_central.nucleo import (
    AbaBase, PALETA, TESSERACT_DEFAULT, _NadaContext, _listar_pdfs,
    _normalizar_ocr, _normalizar_prefixo, _sem_acento, carregar_planilha_funcionarios,
    nome_arquivo_seguro, normalizar_texto, poppler_embutido, resolver_origem)



class AbaRenomearRE(AbaBase):
    def __init__(self, parent, config, var_planilha_global=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 4}

        self.var_entrada      = tk.StringVar(value=config.get("entrada", ""))
        self.var_saida        = tk.StringVar(value=config.get("saida", ""))
        self.var_planilha = var_planilha_global if var_planilha_global is not None else tk.StringVar(value=config.get("planilha", ""))
        self.var_tesseract    = tk.StringVar(value=config.get("tesseract", TESSERACT_DEFAULT))
        caminhos.vincular(self.var_tesseract, "tesseract")
        self.var_modo_data    = tk.StringVar(value=config.get("modo_data", "escanear"))
        self.var_mes          = tk.StringVar(value=config.get("mes", ""))
        self.var_ano          = tk.StringVar(value=config.get("ano", ""))
        self.var_n_paginas    = tk.IntVar(value=config.get("n_paginas", 1))
        self.var_pagina_nome  = tk.IntVar(value=config.get("pagina_nome", 1))
        _modo = config.get("modo_busca", "RE")
        self.var_modo_busca   = tk.StringVar(value=_modo if _modo in ("RE", "NOME", "PREFIXO") else "RE")
        self.var_ignorar_nome = tk.StringVar(value=config.get("ignorar_nome", ""))
        self.var_prefixo      = tk.StringVar(value=config.get("prefixo", "NOME:"))
        self.var_sufixo       = tk.StringVar(value=config.get("sufixo", "ADMISSAO"))
        self.var_prefixo_re   = tk.StringVar(value=config.get("prefixo_re", "FUNCIONARIO"))
        self.var_limiar       = tk.IntVar(value=config.get("limiar_re", 90))
        self.var_incluir_re    = tk.BooleanVar(value=config.get("incluir_re_nome", False))

        # ── Desempenho do OCR ──
        self.var_dpi     = tk.IntVar(value=config.get("dpi_ocr", 200))
        self.var_workers = tk.IntVar(value=config.get("workers_ocr", 4))
        self.var_usar_poppler = tk.BooleanVar(value=config.get("usar_poppler", False))
        self.var_poppler_path = tk.StringVar(value=config.get("poppler_path", "") or poppler_embutido())
        caminhos.vincular(self.var_poppler_path, "poppler")

        self._criar_layout()

    def _criar_layout(self):
        frm_dir = ttk.LabelFrame(self._conteudo, text=" Diretórios & Parâmetros ")
        frm_dir.pack(fill="x", **self.pad)

        self._linha_dir(frm_dir, "Pasta Origem (PDFs):",       self.var_entrada,   0, unico=True)
        self._linha_dir(frm_dir, "Pasta Destino:",             self.var_saida,     1)
        self._linha_dir(frm_dir, "Executável Tesseract:",      self.var_tesseract, 2, arquivo=True)

        frm_busca = ttk.LabelFrame(self._conteudo, text=" Critério de Identificação ")
        frm_busca.pack(fill="x", **self.pad)

        frm_radios = ttk.Frame(frm_busca)
        frm_radios.pack(fill="x", pady=(5, 0))
        ttk.Radiobutton(frm_radios, text="Buscar pelo CÓDIGO (número)",
                        variable=self.var_modo_busca, value="RE").pack(side="left", padx=10)
        ttk.Radiobutton(frm_radios, text="Buscar pelo NOME (Planilha)",
                        variable=self.var_modo_busca, value="NOME").pack(side="left", padx=10)
        ttk.Radiobutton(frm_radios, text="Buscar por PREFIXO e SUFIXO",
                        variable=self.var_modo_busca, value="PREFIXO").pack(side="left", padx=10)

        frm_re_texto = ttk.Frame(frm_busca)
        frm_re_texto.pack(fill="x", padx=10, pady=2)
        ttk.Label(frm_re_texto, text="Prefixo do código:").pack(side="left")
        ent_pref_re = ttk.Entry(frm_re_texto, textvariable=self.var_prefixo_re, width=18)
        ent_pref_re.pack(side="left", padx=5)
        self._tooltip(ent_pref_re, "O texto que vem logo antes do número do código no documento. Ex: MATRÍCULA, CÓDIGO, REGISTRO.\nAcentos são ignorados automaticamente.")

        frm_ps = ttk.Frame(frm_busca)
        frm_ps.pack(fill="x", padx=10, pady=5)
        ttk.Label(frm_ps, text="Prefixo Texto:").pack(side="left")
        ttk.Entry(frm_ps, textvariable=self.var_prefixo, width=15).pack(side="left", padx=(5, 15))
        ttk.Label(frm_ps, text="Sufixo Texto:").pack(side="left")
        ttk.Entry(frm_ps, textvariable=self.var_sufixo, width=15).pack(side="left", padx=5)

        frm_tol = ttk.Frame(frm_busca)
        frm_tol.pack(fill="x", padx=10, pady=(0, 6))
        ttk.Label(frm_tol, text="Tolerância (modo NOME) %:").pack(side="left")
        sb_tol = ttk.Spinbox(frm_tol, from_=50, to=100, textvariable=self.var_limiar, width=5)
        sb_tol.pack(side="left", padx=5)
        self._tooltip(sb_tol, "100% = correspondência exata.\nAbaixo de 100%, tolera erros de OCR no nome (letra trocada, faltando etc.).")

        chk_re_nome = ttk.Checkbutton(
            frm_busca, text="Incluir o código no nome do arquivo de saída (ex: '1234 - NOME.pdf')",
            variable=self.var_incluir_re
        )
        chk_re_nome.pack(anchor="w", padx=10, pady=(0, 8))
        self._tooltip(
            chk_re_nome,
            "No modo 'Buscar pelo CÓDIGO', usa o código já extraído do documento.\n"
            "Nos modos NOME/PREFIXO, procura o código correspondente no cadastro\n"
            "pelo nome identificado. Se não achar o código em nenhum dos dois\n"
            "casos, o arquivo sai só com o nome, sem travar o processamento."
        )

        frm_exc = ttk.LabelFrame(self._conteudo, text=" Exceção (Filtro Dinâmico) ")
        frm_exc.pack(fill="x", **self.pad)
        ttk.Label(frm_exc, text="Nome para IGNORAR:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_exc, textvariable=self.var_ignorar_nome, width=55).grid(
            row=0, column=1, sticky="ew", **self.pad)
        frm_exc.columnconfigure(1, weight=1)

        frm_pag = ttk.LabelFrame(self._conteudo, text=" Divisão de Páginas ")
        frm_pag.pack(fill="x", **self.pad)
        ttk.Label(frm_pag, text="Páginas por documento:").grid(row=0, column=0, sticky="w", **self.pad)
        sb_n = ttk.Spinbox(frm_pag, from_=1, to=500, textvariable=self.var_n_paginas,
                           width=6, command=self._validar_pagina_nome)
        sb_n.grid(row=0, column=1, sticky="w", **self.pad)
        sb_n.bind("<FocusOut>", lambda _: self._validar_pagina_nome())

        ttk.Label(frm_pag, text="Página que contém a info:").grid(
            row=0, column=2, sticky="w", padx=(20, 4), pady=4)
        self.sb_pnome = ttk.Spinbox(frm_pag, from_=1, to=500,
                                    textvariable=self.var_pagina_nome, width=6)
        self.sb_pnome.grid(row=0, column=3, sticky="w", **self.pad)

        # ── Desempenho do OCR ──
        frm_perf = ttk.LabelFrame(self._conteudo, text=" Desempenho do OCR ")
        frm_perf.pack(fill="x", **self.pad)

        ttk.Label(frm_perf, text="Resolução (DPI):").grid(row=0, column=0, sticky="w", **self.pad)
        sb_dpi = ttk.Spinbox(frm_perf, from_=100, to=400, increment=25, textvariable=self.var_dpi, width=6)
        sb_dpi.grid(row=0, column=1, sticky="w", **self.pad)
        self._tooltip(sb_dpi, "Menor DPI = OCR bem mais rápido.\n"
                              "200 já é nítido o suficiente para texto impresso normal.\n"
                              "Só aumente se estiver perdendo precisão em letras pequenas.")

        ttk.Label(frm_perf, text="Páginas em paralelo:").grid(row=0, column=2, sticky="w", padx=(20, 4), pady=4)
        sb_workers = ttk.Spinbox(frm_perf, from_=1, to=16, textvariable=self.var_workers, width=6)
        sb_workers.grid(row=0, column=3, sticky="w", **self.pad)
        self._tooltip(sb_workers, "Quantas páginas o Tesseract processa ao mesmo tempo.\n"
                                  "Aumente até o número de núcleos do seu processador para acelerar.\n"
                                  "Valores muito altos podem travar o computador durante o processo.")

        # ── Poppler ──
        chk_poppler = ttk.Checkbutton(
            frm_perf, text="Renderizar páginas com Poppler (pode dar mais precisão no OCR)",
            variable=self.var_usar_poppler
        )
        chk_poppler.grid(row=1, column=0, columnspan=4, sticky="w", padx=10, pady=(4, 2))
        self._tooltip(
            chk_poppler,
            "Usa o Poppler (pdftoppm) em vez do PyMuPDF para gerar a imagem da página\n"
            "antes do OCR — em alguns PDFs, o resultado sai mais nítido. Exige o Poppler\n"
            "instalado no Windows (não é só 'pip install'). Se não estiver disponível,\n"
            "o programa avisa uma vez e volta a usar o método normal automaticamente."
        )

        ttk.Label(frm_perf, text="Pasta do Poppler (bin):").grid(
            row=2, column=0, sticky="w", padx=10, pady=(0, 6)
        )
        self.ent_poppler = ttk.Entry(frm_perf, textvariable=self.var_poppler_path, width=40)
        self.ent_poppler.grid(row=2, column=1, columnspan=2, sticky="ew",
                              padx=(0, 5), pady=(0, 6))
        self._tooltip(
            self.ent_poppler,
            "Pasta 'bin' de dentro dos arquivos do Poppler para Windows (onde fica o\n"
            "pdftoppm.exe). Deixe em branco se o Poppler já estiver no PATH do sistema."
        )

        ttk.Button(
            frm_perf, text="Selecionar...", width=12,
            command=self._selecionar_poppler
        ).grid(row=2, column=3, sticky="w", padx=(0, 10), pady=(0, 6))

        self.btn_testar_poppler = ttk.Button(
            frm_perf, text="Testar Poppler", width=14,
            command=self._testar_poppler
        )
        self.btn_testar_poppler.grid(row=3, column=0, columnspan=2,
                                     sticky="w", padx=10, pady=(0, 8))

        # dá peso às colunas para a Entry realmente expandir
        frm_perf.columnconfigure(1, weight=1)
        frm_perf.columnconfigure(2, weight=1)

        frm_data = ttk.LabelFrame(self._conteudo, text=" Data de Referência ")
        frm_data.pack(fill="x", **self.pad)
        ttk.Radiobutton(frm_data, text="Não incluir",
                        variable=self.var_modo_data, value="sem_data",
                        command=self._toggle_data).pack(side="left", padx=10)
        ttk.Radiobutton(frm_data, text="Identificar via OCR",
                        variable=self.var_modo_data, value="escanear",
                        command=self._toggle_data).pack(side="left", padx=10)
        ttk.Radiobutton(frm_data, text="Inserção Manual:",
                        variable=self.var_modo_data, value="manual",
                        command=self._toggle_data).pack(side="left", padx=10)

        self.frm_manual_inputs = ttk.Frame(frm_data)
        self.frm_manual_inputs.pack(side="left", padx=5)
        ttk.Label(self.frm_manual_inputs, text="Mês:").grid(row=0, column=0)
        ttk.Entry(self.frm_manual_inputs, textvariable=self.var_mes, width=4).grid(
            row=0, column=1, padx=2)
        ttk.Label(self.frm_manual_inputs, text="Ano:").grid(row=0, column=2)
        ttk.Entry(self.frm_manual_inputs, textvariable=self.var_ano, width=6).grid(
            row=0, column=3, padx=2)
        self._toggle_data()

        self.btn_executar = ttk.Button(
            self._conteudo, text="Iniciar Processamento OCR", command=self._iniciar_thread)
        self.btn_executar.pack(pady=10)

        self._criar_area_log(height=12, expand=True)

    # ───────────────────────── Poppler ─────────────────────────
    def _selecionar_poppler(self):
        pasta = filedialog.askdirectory(
            title="Selecione a pasta 'bin' do Poppler (onde fica o pdftoppm.exe)",
            initialdir=self.var_poppler_path.get() or None,
        )
        if pasta:
            self.var_poppler_path.set(pasta)

    def _testar_poppler(self):
        """Verifica se o pdf2image está instalado e se o pdftoppm responde."""
        try:
            from pdf2image import convert_from_path  # noqa: F401
        except ImportError:
            messagebox.showerror(
                "Poppler",
                "A biblioteca 'pdf2image' não está instalada.\n\n"
                "Instale com:  pip install pdf2image"
            )
            return

        caminho = self.var_poppler_path.get().strip() or None
        exe = "pdftoppm"
        if caminho:
            exe = os.path.join(caminho, "pdftoppm.exe")

        try:
            import subprocess
            resultado = subprocess.run(
                [exe, "-v"],
                capture_output=True,
                text=True,
                timeout=10,
            )
            if resultado.returncode != 0:
                raise RuntimeError(
                    resultado.stderr.strip() or resultado.stdout.strip()
                    or f"código de saída {resultado.returncode}"
                )
        except FileNotFoundError:
            messagebox.showerror(
                "Poppler",
                f"Não encontrei o executável:\n{exe}\n\n"
                "Confirme se a pasta apontada contém o 'pdftoppm.exe'.\n"
                "A pasta correta costuma ser algo como:\n"
                r"poppler-24.02.0\Library\bin"
            )
            return
        except Exception as e:
            messagebox.showerror("Poppler", f"Falha ao executar o Poppler:\n{e}")
            return

        versao = (resultado.stdout or resultado.stderr or "").strip().splitlines()
        versao_txt = versao[0] if versao else "ok"
        messagebox.showinfo(
            "Poppler",
            f"✅ Poppler encontrado e funcionando!\n\n{versao_txt}"
        )



    def obter_config(self) -> dict:
        return {
            "entrada":      self._persistente(self.var_entrada),
            "saida":        self.var_saida.get(),
            "tesseract":    self.var_tesseract.get(),
            "modo_data":    self.var_modo_data.get(),
            "mes":          self.var_mes.get(),
            "ano":          self.var_ano.get(),
            "n_paginas":    self.var_n_paginas.get(),
            "pagina_nome":  self.var_pagina_nome.get(),
            "modo_busca":   self.var_modo_busca.get(),
            "ignorar_nome": self.var_ignorar_nome.get(),
            "prefixo":      self.var_prefixo.get(),
            "sufixo":       self.var_sufixo.get(),
            "prefixo_re":   self.var_prefixo_re.get(),
            "limiar_re":    int(self.var_limiar.get()),
            "dpi_ocr":      int(self.var_dpi.get()),
            "workers_ocr":  int(self.var_workers.get()),
            "usar_poppler": self.var_usar_poppler.get(),
            "poppler_path": self.var_poppler_path.get(),
            "incluir_re_nome": self.var_incluir_re.get(),
        }

    def _linha_dir(self, master, label, var, row, arquivo=False, unico=False):
        ttk.Label(master, text=label).grid(row=row, column=0, sticky="w", **self.pad)
        ttk.Entry(master, textvariable=var, width=55).grid(
            row=row, column=1, sticky="ew", **self.pad)
        cmd = (lambda v=var: v.set(filedialog.askopenfilename())) if arquivo \
            else (lambda v=var: v.set(filedialog.askdirectory()))
        ttk.Button(master, text="...", width=3, command=cmd).grid(
            row=row, column=2, **self.pad)
        if unico:
            self._botao_arquivo(master, var, row, 3)
        master.columnconfigure(1, weight=1)

    def _toggle_data(self):
        estado = "normal" if self.var_modo_data.get() == "manual" else "disabled"
        for child in self.frm_manual_inputs.winfo_children():
            child.configure(state=estado)

    def _validar_pagina_nome(self):
        try:
            n  = self.var_n_paginas.get()
            pn = self.var_pagina_nome.get()
            if pn > n:
                self.var_pagina_nome.set(n)
            self.sb_pnome.config(to=n)
        except tk.TclError:
            pass

    @staticmethod
    def _nome_em_texto(nome_norm: str, texto_norm: str, limiar: float) -> bool:
        if not nome_norm:
            return False
        if nome_norm in texto_norm:
            return True
        if limiar >= 0.999:
            return False
        palavras_nome  = nome_norm.split()
        palavras_texto = texto_norm.split()
        tam = len(palavras_nome)
        if tam == 0 or len(palavras_texto) < tam:
            return False
        for i in range(len(palavras_texto) - tam + 1):
            janela = " ".join(palavras_texto[i : i + tam])
            if difflib.SequenceMatcher(None, nome_norm, janela).ratio() >= limiar:
                return True
        return False

    @staticmethod
    def _ocr_pagina(img, psm=6):
        """Executa o OCR de uma única imagem já renderizada. Roda no thread pool —
        cada chamada dispara um processo tesseract independente, então várias
        páginas são processadas ao mesmo tempo."""
        return pytesseract.image_to_string(img, lang="por", config=f"--psm {psm}") or ""

    def _renderizar_pagina_re(self, caminho_pdf, page, idx, dpi, usar_poppler, poppler_path):
        """Renderiza uma página como imagem PIL pra OCR. Com Poppler ativado,
        tenta pdf2image/pdftoppm primeiro; se falhar por qualquer motivo
        (Poppler não instalado, erro de leitura), cai pro PyMuPDF automaticamente."""
        if usar_poppler:
            try:
                from pdf2image import convert_from_path
                kwargs = {"dpi": dpi, "first_page": idx + 1, "last_page": idx + 1}
                if poppler_path:
                    kwargs["poppler_path"] = poppler_path
                paginas = convert_from_path(caminho_pdf, **kwargs)
                if paginas:
                    return paginas[0].convert("RGB"), None
            except Exception as e:
                return None, str(e)

        pix = page.get_pixmap(dpi=dpi)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        img.load()
        return img, None















    def _processar(self):
        p_ent, _unico = resolver_origem(self.var_entrada.get())
        p_sai        = self.var_saida.get().strip()
        plan         = self.var_planilha.get().strip()
        tess         = self.var_tesseract.get().strip()
        n_paginas    = self.var_n_paginas.get()
        pagina_nome  = self.var_pagina_nome.get()
        modo_busca   = self.var_modo_busca.get()
        nome_ignorar = _sem_acento(self.var_ignorar_nome.get().strip()).upper()
        limiar       = max(0.5, min(1.0, int(self.var_limiar.get()) / 100))
        dpi          = max(100, min(400, int(self.var_dpi.get())))
        n_workers    = max(1, min(16, int(self.var_workers.get())))

        if not os.path.isdir(p_ent) or not os.path.isdir(p_sai):
            self._log("❌ Verifique os caminhos das pastas de origem e destino.")
            return
        # O cadastro só é indispensável nos modos CÓDIGO e NOME; em PREFIXO/SUFIXO o nome vem do próprio documento.
        if modo_busca in ("RE", "NOME") and not os.path.isfile(plan):
            self._log("❌ Os modos CÓDIGO e NOME precisam do cadastro (planilha de pessoas, no topo da janela). "
                      "Sem cadastro, use “Buscar por PREFIXO e SUFIXO”.")
            return

        pytesseract.pytesseract.tesseract_cmd = tess
        self.btn_executar.config(state="disabled")

        try:
            self._log("📊 Carregando planilha de funcionários (base unificada)...")

            base_raw = {}
            if os.path.isfile(plan):
                try:
                    base_raw = carregar_planilha_funcionarios(plan)
                except ValueError as e:
                    self._log(f"❌ {e}")
                    return
            else:
                self._log("ℹ️ Sem planilha: os nomes serão lidos direto do documento (prefixo/sufixo).")

            base_funcionarios = {}
            for re_k, nome_v in base_raw.items():
                re_norm = re_k.lstrip("0") or "0"
                base_funcionarios[re_norm] = nome_v

            if base_funcionarios:
                self._log(f"📊 {len(base_funcionarios)} funcionários carregados.\n")

            if not base_funcionarios and modo_busca in ("RE", "NOME"):
                self._log("❌ Base vazia — verifique a planilha.")
                return

            incluir_re = self.var_incluir_re.get()
            nome_para_re = {}
            if incluir_re:
                # Usado nos modos NOME/PREFIXO, onde o RE não vem direto do
                # documento — busca o RE reverso pelo nome já identificado.
                for re_k, nome_v in base_funcionarios.items():
                    nome_para_re[_sem_acento(nome_v).upper().strip()] = re_k

            pdfs = [
                os.path.join(p_ent, f)
                for f in os.listdir(p_ent)
                if f.lower().endswith(".pdf") and (_unico is None or f == _unico)
            ]
            if not pdfs:
                self._log("⚠️ Nenhum PDF encontrado na pasta de origem.")
                return

            modo_data   = self.var_modo_data.get()
            data_manual = (
                f"{self.var_mes.get().strip().zfill(2)}-{self.var_ano.get().strip()}"
                if modo_data == "manual" else ""
            )

            pref_re_norm = _normalizar_prefixo(self.var_prefixo_re.get())
            if modo_busca == "RE" and not pref_re_norm:
                self._log("❌ Prefixo do código não preenchido.")
                return

            padrao_re = None
            if modo_busca == "RE":
                padrao_re = re.compile(
                    rf"\b{re.escape(pref_re_norm)}\s*[:\-]?\s*(\d+)",
                    re.IGNORECASE,
                )
                self._log(f"🔎 Regex do código em uso: {padrao_re.pattern}")

            if modo_busca == "NOME":
                self._log(f"🔎 Modo NOME  |  Tolerância: {int(limiar * 100)}%")

            self._log(f"⚙️ OCR: {dpi} DPI  |  {n_workers} página(s) em paralelo\n")
            contador_nao_identificado = 1
            gerados_total = 0
            usar_poppler = self.var_usar_poppler.get()
            poppler_path = self.var_poppler_path.get().strip()
            poppler_avisado = False

            for num_pdf, pdf_path in enumerate(pdfs, 1):
                if self._cancelado():
                    self._log("⏹ Operação cancelada pelo usuário.")
                    return
                self._set_status(f"Arquivo {num_pdf}/{len(pdfs)}")
                self._log(f"📄 {os.path.basename(pdf_path)}")
                doc           = fitz.open(pdf_path)
                total_paginas = len(doc)
                nomes_count   = {}

                # ── Fase 1 (sequencial, rápida): monta a lista de grupos e
                #    renderiza só a página de identificação de cada grupo ──
                grupos_info = []

                def _render_pag(i_pg):
                    nonlocal usar_poppler, poppler_avisado
                    page = doc.load_page(i_pg)
                    if usar_poppler:
                        img, erro = self._renderizar_pagina_re(
                            pdf_path, page, i_pg, dpi, usar_poppler, poppler_path
                        )
                        if erro and not poppler_avisado:
                            self._log(
                                f"  ⚠️ Poppler indisponível ({erro}) — usando o método normal "
                                f"(PyMuPDF) pelo resto do processamento."
                            )
                            poppler_avisado = True
                            usar_poppler = False
                        if img is None:
                            img, _ = self._renderizar_pagina_re(
                                pdf_path, page, i_pg, dpi, False, poppler_path
                            )
                    else:
                        img, _ = self._renderizar_pagina_re(
                            pdf_path, page, i_pg, dpi, False, poppler_path
                        )
                    img.load()  # materializa os pixels antes de fechar o doc/soltar o pixmap
                    return img

                for grupo_idx, inicio in enumerate(range(0, total_paginas, n_paginas)):
                    fim      = min(inicio + n_paginas - 1, total_paginas - 1)
                    idx_nome = inicio + (pagina_nome - 1)
                    if idx_nome > fim:
                        continue
                    paginas_ler = [idx_nome]
                    imgs_grupo = [_render_pag(i_pg) for i_pg in paginas_ler]
                    grupos_info.append({
                        "grupo_num": grupo_idx + 1,
                        "inicio": inicio,
                        "fim": fim,
                        "img": imgs_grupo[0],
                        "imgs": imgs_grupo,
                    })

                # ── Fase 2 (paralela): OCR de todas as páginas de identificação
                #    do PDF ao mesmo tempo, usando várias instâncias do tesseract ──
                textos_ocr = [None] * len(grupos_info)
                partes_ocr = [[""] * len(g["imgs"]) for g in grupos_info]
                if grupos_info:
                    with concurrent.futures.ThreadPoolExecutor(max_workers=n_workers) as executor:
                        futuros = {
                            executor.submit(self._ocr_pagina, im): (i, j)
                            for i, g in enumerate(grupos_info) for j, im in enumerate(g["imgs"])
                        }
                        for futuro in concurrent.futures.as_completed(futuros):
                            i, j = futuros[futuro]
                            if self._cancelado():
                                continue
                            try:
                                partes_ocr[i][j] = futuro.result() or ""
                            except Exception as e:
                                self._log(f"  ⚠️ Erro de OCR na página do grupo {grupos_info[i]['grupo_num']}: {e}")
                    for i in range(len(grupos_info)):
                        textos_ocr[i] = "\n".join(partes_ocr[i])

                if self._cancelado():
                    self._log("⏹ Operação cancelada pelo usuário.")
                    doc.close()
                    return

                # ── Fase 3 (sequencial, rápida): usa o texto já OCR'ado de cada
                #    grupo para identificar RE/Nome, extrair data e salvar o PDF ──
                for i, g in enumerate(grupos_info):
                    if self._cancelado():
                        self._log("⏹ Operação cancelada pelo usuário.")
                        doc.close()
                        return

                    grupo_num = g["grupo_num"]
                    inicio    = g["inicio"]
                    fim       = g["fim"]
                    texto     = textos_ocr[i] or ""

                    nome_final_func = None
                    motivo_falha    = ""
                    mes_ano         = ""
                    re_val          = None

                    if not texto.strip():
                        motivo_falha = "Sem texto detectado pelo OCR"
                    else:
                        texto_limpo = _normalizar_ocr(texto)

                        if modo_data == "manual":
                            mes_ano = data_manual

                        elif modo_data == "escanear":
                            m = re.search(
                                r"MES\s*/?\s*ANO\s+REF\s*[:\-]?\s*(\d{1,2})[\s/]+(\d{4})\b",
                                texto_limpo,
                            )
                            if m:
                                mes_ano = f"{m.group(1).zfill(2)}-{m.group(2)}"

                            if not mes_ano:
                                m2 = re.search(
                                    r"\bDATA\s*[:\-]?\s*\d{1,2}[\s/]+(\d{1,2})[\s/]+(\d{4})\b",
                                    texto_limpo,
                                )
                                if m2:
                                    mes_ano = f"{m2.group(1).zfill(2)}-{m2.group(2)}"

                        if modo_busca == "RE":
                            match_re = padrao_re.search(texto_limpo)
                            if not match_re:
                                motivo_falha = f"Padrão '{pref_re_norm} + número' não encontrado no OCR"
                            else:
                                re_raw = match_re.group(1)
                                re_val = str(int(re_raw))
                                self._log(f"  → Código extraído: '{re_raw}' → chave '{re_val}'")
                                nome_candidato = base_funcionarios.get(re_val)
                                if not nome_candidato:
                                    motivo_falha = f"Código '{re_val}' não consta no cadastro carregado"
                                elif nome_ignorar and _sem_acento(nome_candidato).upper() == nome_ignorar:
                                    motivo_falha = f"Código pertence à exceção configurada ({nome_candidato})"
                                else:
                                    nome_final_func = nome_candidato

                        elif modo_busca == "NOME":
                            for nome_cand in sorted(base_funcionarios.values(), key=len, reverse=True):
                                nome_norm = _sem_acento(nome_cand).upper()
                                if nome_ignorar and nome_norm == nome_ignorar:
                                    continue
                                if self._nome_em_texto(nome_norm, texto_limpo, limiar):
                                    nome_final_func = nome_cand
                                    break
                            if not nome_final_func:
                                motivo_falha = (
                                    f"Nenhum nome válido localizado no OCR "
                                    f"(tolerância {int(limiar * 100)}%)"
                                )

                        elif modo_busca == "PREFIXO":
                            pref_norm = _normalizar_prefixo(self.var_prefixo.get())
                            suf_norm  = _sem_acento(self.var_sufixo.get()).upper().strip()
                            if not pref_norm or not suf_norm:
                                motivo_falha = "Prefixo ou Sufixo não preenchidos"
                            else:
                                padrao_ps = re.compile(
                                    rf"{re.escape(pref_norm)}\s*:?\s*(.*?)\s+{re.escape(suf_norm)}",
                                    re.IGNORECASE,
                                )
                                m = padrao_ps.search(texto_limpo)
                                if m:
                                    extraido = m.group(1).strip()
                                    if nome_ignorar and _sem_acento(extraido).upper() == nome_ignorar:
                                        motivo_falha = f"Nome extraído marcado como exceção ({extraido})"
                                    else:
                                        nome_final_func = extraido
                                else:
                                    motivo_falha = f"Padrão '{pref_norm} … {suf_norm}' não encontrado"

                    if not nome_final_func:
                        self._log(
                            f"  ⚠️ Grupo {grupo_num} (págs {inicio+1}–{fim+1}): "
                            f"{motivo_falha}. -> Gerando arquivo genérico."
                        )
                        final_out = f"Nao-Identificado-{contador_nao_identificado:02d}.pdf"
                        contador_nao_identificado += 1
                    else:
                        nome_limpo  = re.sub(r'[\\/*?:"<>|]', "", nome_final_func).strip()

                        re_para_nome = ""
                        if incluir_re:
                            if re_val:
                                re_para_nome = re_val
                            else:
                                re_para_nome = nome_para_re.get(
                                    _sem_acento(nome_final_func).upper().strip(), ""
                                )
                            if not re_para_nome:
                                self._log(
                                    f"  ⚠️ '{nome_final_func}': código não localizado pra incluir no "
                                    f"nome — arquivo sai só com o nome."
                                )

                        str_data   = f" {mes_ano}" if mes_ano else ""
                        chave_nome = f"{nome_limpo}{str_data}"

                        if re_para_nome:
                            chave_nome = f"{re_para_nome} - {chave_nome}"

                        nomes_count[chave_nome] = nomes_count.get(chave_nome, 0) + 1
                        sufixo_dup  = (
                            f" {nomes_count[chave_nome]:02d}"
                            if nomes_count[chave_nome] > 1 else ""
                        )
                        final_out = f"{chave_nome}{sufixo_dup}.pdf"

                    doc_saida = fitz.open()
                    doc_saida.insert_pdf(doc, from_page=inicio, to_page=fim)
                    doc_saida.save(os.path.join(p_sai, final_out))
                    doc_saida.close()

                    gerados_total += 1
                    self._log(
                        f"  ✓ Grupo {grupo_num} (págs {inicio+1}–{fim+1}) → {final_out}"
                    )

                doc.close()

            nao_ident = contador_nao_identificado - 1
            resumo = f"\n✨ Concluído — {gerados_total} arquivo(s) gerado(s)"
            if nao_ident:
                resumo += f" · ⚠️ {nao_ident} não identificado(s)"
            self._log(resumo)

        except Exception as e:
            import traceback
            self._log(f"❌ Falha no processamento: {e}")
            self._log(traceback.format_exc())
        finally:
            self.btn_executar.config(state="normal")


class AbaRenomearCorrige(AbaBase):
    def __init__(self, parent, config, var_planilha_global=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}

        self.var_pdfs  = tk.StringVar(value=config.get("pdfs", ""))
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_xlsx = var_planilha_global if var_planilha_global is not None else tk.StringVar(value=config.get("xlsx", ""))

        self.var_busca_re      = tk.BooleanVar(value=config.get("busca_re", True))
        self.var_busca_nome    = tk.BooleanVar(value=config.get("busca_nome", True))
        self.var_escolher_nome = tk.BooleanVar(value=config.get("escolher_nome", False))
        self.var_prefixo_re    = tk.StringVar(value=config.get("prefixo_re", config.get("prefixo_ativo", "funcionario")))
        self.var_modelo_nome   = tk.StringVar(value=config.get("modelo_nome", "{CODIGO} - {NOME}"))

        self._criar_layout()

    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Diretórios & Filtros ")
        frm.pack(fill="x", **self.pad)

        ttk.Label(frm, text="Pasta Origem PDFs:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_pdfs, width=55).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm, text="...", width=3, command=lambda: self.var_pdfs.set(filedialog.askdirectory())).grid(row=0, column=2, **self.pad)
        self._botao_arquivo(frm, self.var_pdfs, 0, 3)

        ttk.Label(frm, text="Pasta Destino:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_saida, width=55).grid(row=1, column=1, sticky="ew", **self.pad)
        ttk.Button(frm, text="...", width=3, command=lambda: self.var_saida.set(filedialog.askdirectory())).grid(row=1, column=2, **self.pad)
        frm.columnconfigure(1, weight=1)

        frm_busca = ttk.LabelFrame(self._conteudo, text=" Critérios de Busca e Nome do Arquivo ")
        frm_busca.pack(fill="x", **self.pad)
        ttk.Checkbutton(
            frm_busca, text="Buscar por código", variable=self.var_busca_re
        ).grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Checkbutton(
            frm_busca, text="Buscar por Nome", variable=self.var_busca_nome
        ).grid(row=0, column=1, sticky="w", **self.pad)
        ttk.Checkbutton(
            frm_busca,
            text="Escolher nome",
            variable=self.var_escolher_nome,
            command=self._atualizar_estado_modelo_nome,
        ).grid(row=0, column=2, sticky="w", **self.pad)

        ttk.Label(frm_busca, text="Prefixo do código:").grid(row=1, column=0, sticky="w", **self.pad)
        ent_pref_re4 = ttk.Entry(frm_busca, textvariable=self.var_prefixo_re, width=20)
        ent_pref_re4.grid(row=1, column=1, sticky="w", **self.pad)
        self._tooltip(ent_pref_re4, "Deixe em branco para buscar apenas o número do código, sem prefixo.")

        ttk.Label(frm_busca, text="Nome do Arquivo:").grid(row=3, column=0, sticky="w", **self.pad)
        self.entry_modelo_nome = ttk.Entry(frm_busca, textvariable=self.var_modelo_nome, width=30)
        self.entry_modelo_nome.grid(row=3, column=1, columnspan=2, sticky="ew", **self.pad)
        self._tooltip(self.entry_modelo_nome,
                      "Com código/nome marcado, use {CODIGO} e {NOME}.\n"
                      "Sem busca marcada (só limpeza), use {ARQUIVO} para o nome original, "
                      "ou texto fixo (ex: Corrigido).")
        self._atualizar_estado_modelo_nome()

        self.btn_executar = ttk.Button(self._conteudo, text="Executar Filtragem e Renomeação", command=self._iniciar_thread)
        self.btn_executar.pack(pady=10)

        self._criar_area_log(height=12, expand=True)

    def _atualizar_estado_modelo_nome(self):
        estado = "normal" if self.var_escolher_nome.get() else "disabled"
        self.entry_modelo_nome.config(state=estado)

    def obter_config(self) -> dict:
        return {
            "pdfs": self._persistente(self.var_pdfs),
            "saida": self.var_saida.get(),
            "busca_re": self.var_busca_re.get(),
            "busca_nome": self.var_busca_nome.get(),
            "prefixo_re": self.var_prefixo_re.get(),
            "escolher_nome": self.var_escolher_nome.get(),
            "modelo_nome": self.var_modelo_nome.get(),
        }



    def _carregar_base(self, caminho_xlsx):
        base_raw = carregar_planilha_funcionarios(caminho_xlsx)
        return {re_k: normalizar_texto(nome_v) for re_k, nome_v in base_raw.items()}

    def _texto_corresponde(self, txt_norm, re_f, nome_f):
        if self.var_busca_re.get() and re_f:
            if re_f in txt_norm:
                return True

            prefixo = self.var_prefixo_re.get().strip()
            if prefixo:
                prefixo_norm = normalizar_texto(prefixo)
                if prefixo_norm:
                    padrao = rf"{re.escape(prefixo_norm)}[:\-\s]*{re.escape(re_f)}\b"
                    if re.search(padrao, txt_norm):
                        return True

        if self.var_busca_nome.get() and nome_f and nome_f in txt_norm:
            return True

        return False

    def _obter_texto_pagina(self, page):
        texto_digital = (page.get_text("text") or "").strip()
        if texto_digital:
            texto_bruto = texto_digital
        else:
            pix_ocr = page.get_pixmap(dpi=150)
            img = Image.open(io.BytesIO(pix_ocr.tobytes("png")))
            texto_bruto = pytesseract.image_to_string(img, lang="por") or ""
        return normalizar_texto(texto_bruto)

    def _tem_texto_significativo(self, txt_norm):
        return bool(re.search(r"[0-9A-Za-z]", txt_norm or ""))

    def _nome_arquivo_unico(self, pasta, nome_arquivo):
        base, ext = os.path.splitext(nome_arquivo)
        candidato = nome_arquivo
        contador = 2
        while os.path.exists(os.path.join(pasta, candidato)):
            candidato = f"{base} ({contador}){ext}"
            contador += 1
        return candidato

    def _montar_nome_arquivo_simples(self, pdf_path):
        nome_original = os.path.splitext(os.path.basename(pdf_path))[0]
        template = self.var_modelo_nome.get().strip() or "{ARQUIVO} - Corrigido"
        contexto = {"ARQUIVO": nome_original}
        try:
            nome_base = template.format(**contexto)
        except (KeyError, IndexError, ValueError):
            self._log(f"  ⚠️ Modelo de nome inválido, usando padrão para '{nome_original}'.")
            nome_base = f"{nome_original} - Corrigido"

        nome_base = re.sub(r"\s{2,}", " ", nome_base).strip(" -")
        return f"{nome_arquivo_seguro(nome_base)}.pdf"

    def _montar_nome_arquivo(self, re_f, nome_f):
        if self.var_escolher_nome.get():
            template = self.var_modelo_nome.get().strip() or "{CODIGO} - {NOME}"
        else:
            template = "{CODIGO} - {NOME}"

        contexto = {
            "RE": re_f,                       # nome antigo do campo: modelos já salvos com {RE} continuam valendo
            "CODIGO": re_f,
            "NOME": nome_arquivo_seguro(nome_f),
        }
        try:
            nome_base = template.format(**contexto)
        except (KeyError, IndexError, ValueError):
            self._log(f"  ⚠️ Modelo de nome inválido, usando padrão para o código {re_f}.")
            nome_base = f"{re_f} - {contexto['NOME']}"

        nome_base = re.sub(r"\s{2,}", " ", nome_base).strip(" -")
        return f"{nome_base}.pdf"

    def _processar(self):
        p_orig, _unico = resolver_origem(self.var_pdfs.get())
        p_dest = self.var_saida.get().strip()
        p_xlsx = self.var_xlsx.get().strip()

        usa_busca = self.var_busca_re.get() or self.var_busca_nome.get()
        modo_simples = not usa_busca

        if not os.path.isdir(p_orig) or not os.path.isdir(p_dest):
            self._log("❌ Preencha a pasta de origem e a pasta de destino de forma válida.")
            return

        if usa_busca and not os.path.isfile(p_xlsx):
            self._log("❌ Selecione o cadastro (planilha de pessoas) para buscar por código/nome.")
            return

        if modo_simples and not self.var_escolher_nome.get():
            self._log("❌ Marque 'Buscar por código' / 'Buscar por Nome' ou 'Escolher nome' para definir como salvar o arquivo.")
            return

        self.btn_executar.config(state="disabled")
        try:
            base_dados = {}
            if usa_busca:
                self._log("📊 Indexando planilha de funcionários (base unificada)...")
                try:
                    base_dados = self._carregar_base(p_xlsx)
                except ValueError as e:
                    self._log(f"❌ {e}")
                    return
                self._log(f"  ✔ {len(base_dados)} funcionários carregados.")

            self._log("🔍 Analisando e removendo páginas em branco...")
            arquivos = [os.path.join(p_orig, f) for f in os.listdir(p_orig) if f.lower().endswith(".pdf") and (_unico is None or f == _unico)]

            gerados_total = 0
            for num_pdf, pdf_path in enumerate(arquivos, 1):
                if self._cancelado():
                    self._log("⏹ Operação cancelada pelo usuário.")
                    return
                self._set_status(f"Arquivo {num_pdf}/{len(arquivos)}")
                self._log(f"\nDocumento: {os.path.basename(pdf_path)}")
                doc = fitz.open(pdf_path)

                if modo_simples:
                    paginas_validas = []
                    for idx in range(len(doc)):
                        page = doc.load_page(idx)
                        txt_norm = self._obter_texto_pagina(page)
                        if not self._tem_texto_significativo(txt_norm):
                            self._log(f"  ➔ Pág {idx+1}: Descartada (sem texto).")
                            continue
                        paginas_validas.append(idx)

                    if paginas_validas:
                        doc_saida = fitz.open()
                        for p in paginas_validas:
                            doc_saida.insert_pdf(doc, from_page=p, to_page=p)

                        out_name = self._nome_arquivo_unico(p_dest, self._montar_nome_arquivo_simples(pdf_path))
                        doc_saida.save(os.path.join(p_dest, out_name))
                        doc_saida.close()
                        gerados_total += 1
                        self._log(f"  >> Criado limpo: {out_name}")
                    else:
                        self._log("  ⚠️ Nenhuma página válida sobrou após remover as páginas em branco.")

                    doc.close()
                    continue

                resultado = {}
                for idx in range(len(doc)):
                    page = doc.load_page(idx)
                    txt_norm = self._obter_texto_pagina(page)
                    if not self._tem_texto_significativo(txt_norm):
                        self._log(f"  ➔ Pág {idx+1}: Descartada (sem texto).")
                        continue

                    chave_encontrada = None
                    for re_f, nome_f in base_dados.items():
                        if self._texto_corresponde(txt_norm, re_f, nome_f):
                            chave_encontrada = (re_f, nome_f)
                            break

                    if chave_encontrada:
                        resultado.setdefault(chave_encontrada, []).append(idx)
                        self._log(f"  ✓ Pág {idx+1}: Mapeada para o código {chave_encontrada[0]}")

                doc.close()

                if resultado:
                    doc_orig = fitz.open(pdf_path)
                    for (re_f, nome_f), paginas in resultado.items():
                        doc_saida = fitz.open()
                        for p in paginas:
                            doc_saida.insert_pdf(doc_orig, from_page=p, to_page=p)

                        out_name = self._montar_nome_arquivo(re_f, nome_f)
                        doc_saida.save(os.path.join(p_dest, out_name))
                        doc_saida.close()
                        gerados_total += 1
                        self._log(f"  >> Criado limpo: {out_name}")
                    doc_orig.close()

            self._log(f"\n✨ Concluído — {gerados_total} arquivo(s) gerado(s).")
        except Exception as e:
            self._log(f"❌ Erro operacional: {e}")
        finally:
            self.btn_executar.config(state="normal")

class AbaRenomeia(AbaBase):
    def __init__(self, parent, config, var_planilha_global=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}

        self.var_planilha = var_planilha_global if var_planilha_global is not None else tk.StringVar(value=config.get("planilha", ""))
        self.var_entrada  = tk.StringVar(value=config.get("entrada",  ""))
        self.var_saida    = tk.StringVar(value=config.get("saida",    ""))

        self.var_modo = tk.StringVar(value=config.get("modo", "RE"))
        self.var_re   = tk.StringVar(value=config.get("re",   ""))
        self.var_nome = tk.StringVar(value=config.get("nome", ""))
        self.var_ordem = tk.StringVar(value=config.get("ordem_arquivos", "pasta"))

        self._criar_layout(config)
        self._alternar_modo()

    def _criar_layout(self, config):
        frm_caminhos = ttk.LabelFrame(self._conteudo, text=" Configurações de Pastas ")
        frm_caminhos.pack(fill="x", **self.pad)
        self._criar_linha_selecao(frm_caminhos, "Pasta de Entrada:",         self.var_entrada,  0, unico=True)
        self._criar_linha_selecao(frm_caminhos, "Pasta de Saída:",           self.var_saida,    1)

        frm_func = ttk.LabelFrame(self._conteudo, text=" Dados do Funcionário ")
        frm_func.pack(fill="x", **self.pad)

        ttk.Label(frm_func, text="Modo de Busca:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Radiobutton(frm_func, text="Por código (Auto)",    value="RE",   variable=self.var_modo, command=self._alternar_modo).grid(row=0, column=1, sticky="w", **self.pad)
        ttk.Radiobutton(frm_func, text="Digitar Nome Direto", value="Nome", variable=self.var_modo, command=self._alternar_modo).grid(row=0, column=2, sticky="w", **self.pad)

        ttk.Label(frm_func, text="Código:").grid(row=1, column=0, sticky="w", **self.pad)
        self.ent_re = ttk.Entry(frm_func, textvariable=self.var_re, width=20)
        self.ent_re.grid(row=1, column=1, sticky="w", **self.pad)
        self.ent_re.bind("<FocusOut>", lambda e: self._buscar_nome_por_re())
        self.ent_re.bind("<Return>",   lambda e: self._buscar_nome_por_re())

        self.btn_buscar = ttk.Button(frm_func, text="Buscar código", command=self._buscar_nome_por_re)
        self.btn_buscar.grid(row=1, column=2, sticky="w", **self.pad)

        ttk.Label(frm_func, text="Funcionário:").grid(row=2, column=0, sticky="w", **self.pad)
        self.ent_nome = ttk.Entry(frm_func, textvariable=self.var_nome, width=60)
        self.ent_nome.grid(row=2, column=1, columnspan=2, sticky="ew", **self.pad)

        frm_ordem = ttk.LabelFrame(self._conteudo, text=" Ordem dos Arquivos na Pasta ")
        frm_ordem.pack(fill="x", **self.pad)
        rb_pasta = ttk.Radiobutton(
            frm_ordem, text="Ordem da pasta (data de criação — bate com o Explorer)",
            variable=self.var_ordem, value="pasta"
        )
        rb_pasta.pack(anchor="w", padx=10, pady=(6, 2))
        self._tooltip(
            rb_pasta,
            "No Windows, é o momento em que o arquivo apareceu nesta pasta. "
            "Geralmente é o que você quer para arquivos escaneados ou copiados."
        )
        ttk.Radiobutton(
            frm_ordem, text="Alfabética (ordem natural — 2.pdf antes de 10.pdf)",
            variable=self.var_ordem, value="alfabetica"
        ).pack(anchor="w", padx=10, pady=(2, 6))

        frm_lista = ttk.LabelFrame(
            self._conteudo,
            text=" Lista de Sufixos (Um por linha, aplicados na ordem dos arquivos na pasta) "
        )
        frm_lista.pack(fill="both", expand=True, **self.pad)

        self.txt_sufixos = scrolledtext.ScrolledText(frm_lista, height=5, font=("Consolas", 10))
        self.txt_sufixos.pack(fill="both", expand=True, padx=5, pady=5)

        if "sufixos" in config and config["sufixos"]:
            self.txt_sufixos.insert("1.0", config["sufixos"])
        else:
            self.txt_sufixos.insert("1.0", "RG\nCPF\nCARTEIRA DE TRABALHO\n")

        self.btn_executar = ttk.Button(self._conteudo, text="Executar Renomeação", command=self._iniciar_thread)
        self.btn_executar.pack(pady=5)

        self._criar_area_log(height=7, expand=False)

    @staticmethod
    def _chave_ordem_natural(nome):
        """Ordena '2.pdf' antes de '10.pdf' — separa o nome em pedaços de texto e
        número, comparando números como número (não como texto caractere a caractere)."""
        return [
            int(pedaco) if pedaco.isdigit() else pedaco.lower()
            for pedaco in re.split(r'(\d+)', nome)
        ]

    def _alternar_modo(self):
        if self.var_modo.get() == "RE":
            self.ent_re.config(state="normal")
            self.btn_buscar.config(state="normal")
            self.ent_nome.config(state="readonly")
        else:
            self.ent_re.config(state="disabled")
            self.btn_buscar.config(state="disabled")
            self.ent_nome.config(state="normal")

    def _buscar_nome_por_re(self):
        if self.var_modo.get() != "RE":
            return
        re_digitado = self.var_re.get().strip()
        if not re_digitado:
            return
        planilha = self.var_planilha.get().strip()
        if not os.path.exists(planilha):
            self._log("❌ Erro: Planilha de funcionários não encontrada.")
            return
        try:
            funcionarios = carregar_planilha_funcionarios(planilha)
            self.ent_nome.config(state="normal")
            if re_digitado in funcionarios:
                self.var_nome.set(funcionarios[re_digitado])
                self._log(f"✔ Código {re_digitado} localizado: {funcionarios[re_digitado]}")
            else:
                self.var_nome.set("")
                self._log(f"⚠ Código {re_digitado} não encontrado no cadastro.")
            self.ent_nome.config(state="readonly")
        except ValueError as e:
            self._log(f"❌ {e}")
        except Exception as e:
            self._log(f"❌ Erro ao ler a planilha: {e}")

    def obter_config(self) -> dict:
        return {
            "entrada":  self._persistente(self.var_entrada),
            "saida":    self.var_saida.get(),
            "modo":     self.var_modo.get(),
            "re":       self.var_re.get(),
            "nome":     self.var_nome.get(),
            "ordem_arquivos": self.var_ordem.get(),
            "sufixos":  self.txt_sufixos.get("1.0", "end-1c")
        }

    def _criar_linha_selecao(self, master, label, var, row, arquivo=False, unico=False):
        ttk.Label(master, text=label).grid(row=row, column=0, sticky="w", **self.pad)
        ttk.Entry(master, textvariable=var, width=60).grid(row=row, column=1, sticky="ew", **self.pad)
        cmd = lambda: var.set(filedialog.askopenfilename() if arquivo else filedialog.askdirectory())
        ttk.Button(master, text="...", width=3, command=cmd).grid(row=row, column=2, **self.pad)
        if unico:
            self._botao_arquivo(master, var, row, 3)
        master.columnconfigure(1, weight=1)



    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            if self.var_modo.get() == "RE" and not self.var_nome.get().strip():
                self._buscar_nome_por_re()
            nome_funcionario = self.var_nome.get().strip()
            pasta_ent, _unico = resolver_origem(self.var_entrada.get())
            pasta_sai = self.var_saida.get().strip()
            if not nome_funcionario:
                self._log("❌ Erro: Defina um funcionário válido antes de executar.")
                return
            if not os.path.exists(pasta_ent):
                self._log(f"❌ Erro: Pasta de entrada não localizada: '{pasta_ent}'")
                return
            candidatos = [f for f in os.listdir(pasta_ent) if os.path.isfile(os.path.join(pasta_ent, f)) and (_unico is None or f == _unico)]
            if self.var_ordem.get() == "pasta":
                arquivos = sorted(
                    candidatos,
                    key=lambda f: (os.path.getctime(os.path.join(pasta_ent, f)), self._chave_ordem_natural(f))
                )
                self._log("🗂 Ordem dos arquivos na pasta (data de criação):")
            else:
                arquivos = sorted(candidatos, key=self._chave_ordem_natural)
                self._log("🗂 Ordem alfabética (natural):")

            for f in arquivos:
                caminho_f = os.path.join(pasta_ent, f)
                dt_criacao = time.strftime("%d/%m/%Y %H:%M:%S", time.localtime(os.path.getctime(caminho_f)))
                self._log(f"   • {f}  (criação: {dt_criacao})")

            if not arquivos:
                self._log("⚠ Nenhum arquivo encontrado na pasta de entrada.")
                return
            sufixos = [l.strip() for l in self.txt_sufixos.get("1.0", "end").splitlines()
                       if l.strip() and not l.strip().startswith("#")]
            if not sufixos:
                self._log("❌ Erro: A lista de sufixos está vazia.")
                return
            self._log(f"📁 Encontrados {len(arquivos)} arquivos na entrada.")
            os.makedirs(pasta_sai, exist_ok=True)
            for indice, sufixo in enumerate(sufixos):
                if indice >= len(arquivos):
                    self._log(f"⚠ Faltou arquivo para o sufixo: '{sufixo}'")
                    break
                arq_original = arquivos[indice]
                _, extensao  = os.path.splitext(arq_original)
                novo_nome    = nome_arquivo_seguro(f"{nome_funcionario} - {sufixo}")
                caminho_sai  = os.path.join(pasta_sai, f"{novo_nome}{extensao}")
                contador = 2
                while os.path.exists(caminho_sai):
                    caminho_sai = os.path.join(pasta_sai, f"{novo_nome}_{contador}{extensao}")
                    contador += 1
                shutil.copy2(os.path.join(pasta_ent, arq_original), caminho_sai)
                self._log(f"  ✓ {arq_original} ➔ {os.path.basename(caminho_sai)}")
            self._log("\n✨ Processamento concluído!")
        except Exception as e:
            self._log(f"❌ Erro operacional: {e}")
        finally:
            self.btn_executar.config(state="normal")

class AbaBuscarNomePaginas(AbaBase):

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}

        self.var_nome     = tk.StringVar(value=config.get("nome_busca",    ""))
        self.var_entrada  = tk.StringVar(value=config.get("entrada_busca", ""))
        self.var_saida    = tk.StringVar(value=config.get("saida_busca",   ""))
        self.var_limiar   = tk.IntVar(  value=config.get("limiar_busca",   85))
        self.var_modo_ocr = tk.StringVar(value=config.get("modo_ocr_busca", "auto"))
        self.var_modo_busca_nome = tk.StringVar(value=config.get("modo_busca_nome", "conteudo"))
        self.var_usar_ano_mes = tk.BooleanVar(value=config.get("usar_ano_mes", True))

        self._criar_layout()

    def _criar_layout(self):
        frm_busca = ttk.LabelFrame(self._conteudo, text=" Nome a Buscar ")
        frm_busca.pack(fill="x", **self.pad)

        ttk.Label(frm_busca, text="Nome do Funcionário:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_busca, textvariable=self.var_nome, width=45).grid(row=0, column=1, sticky="ew", **self.pad)
        frm_busca.columnconfigure(1, weight=1)

        ttk.Label(frm_busca, text="Taxa de Correspondência (%):").grid(row=1, column=0, sticky="w", **self.pad)
        sb_tol11 = ttk.Spinbox(frm_busca, from_=50, to=100, textvariable=self.var_limiar, width=5)
        sb_tol11.grid(row=1, column=1, sticky="w", **self.pad)
        self._tooltip(sb_tol11, "Quanto menor, mais tolerante a erros de digitação ou OCR no nome.")

        frm_ocr = ttk.Frame(frm_busca)
        frm_ocr.grid(row=3, column=0, columnspan=2, sticky="w", padx=10, pady=(2, 2))
        ttk.Label(frm_ocr, text="Uso de OCR:").pack(side="left", padx=(0, 8))
        ttk.Radiobutton(frm_ocr, text="Automático (texto direto, OCR só se precisar)",
                        variable=self.var_modo_ocr, value="auto").pack(side="left", padx=4)
        ttk.Radiobutton(frm_ocr, text="Forçar sempre",
                        variable=self.var_modo_ocr, value="forcar").pack(side="left", padx=4)
        rb_nunca = ttk.Radiobutton(frm_ocr, text="Nunca usar OCR",
                        variable=self.var_modo_ocr, value="nunca")
        rb_nunca.pack(side="left", padx=4)
        self._tooltip(
            rb_nunca,
            "Só usa o texto que já existe no PDF (rápido, sem abrir o Tesseract).\n"
            "Páginas sem camada de texto (escaneadas) são ignoradas na busca por\n"
            "conteúdo — combine com 'Verificar o nome do arquivo' pra ainda\n"
            "capturar esses casos pelo nome do arquivo."
        )

        frm_modo_busca = ttk.LabelFrame(self._conteudo, text=" Onde Buscar o Nome ")
        frm_modo_busca.pack(fill="x", **self.pad)
        ttk.Radiobutton(
            frm_modo_busca, text="Só no conteúdo das páginas",
            variable=self.var_modo_busca_nome, value="conteudo"
        ).pack(anchor="w", padx=10, pady=(6, 2))
        rb_hibrido = ttk.Radiobutton(
            frm_modo_busca, text="Nome do arquivo primeiro; se não bater, procura no conteúdo",
            variable=self.var_modo_busca_nome, value="hibrido"
        )
        rb_hibrido.pack(anchor="w", padx=10, pady=2)
        self._tooltip(
            rb_hibrido,
            "Útil quando a pasta mistura arquivos já nomeados com arquivos em\n"
            "lote que ainda precisam de busca por página."
        )
        rb_so_nome = ttk.Radiobutton(
            frm_modo_busca, text="Só no nome do arquivo (nunca abre/lê o PDF)",
            variable=self.var_modo_busca_nome, value="so_nome"
        )
        rb_so_nome.pack(anchor="w", padx=10, pady=(2, 6))
        self._tooltip(
            rb_so_nome,
            "Pra quando os PDFs escaneados já estão nomeados com a pessoa.\n"
            "Não roda OCR, não extrai texto — só compara o nome do arquivo,\n"
            "muito mais rápido. Arquivos que baterem são copiados direto."
        )

        chk_ano_mes = ttk.Checkbutton(
            frm_busca,
            text="Detectar Ano/Mês pela estrutura de pastas (ex: 2024/02.2024/...)",
            variable=self.var_usar_ano_mes
        )
        chk_ano_mes.grid(row=5, column=0, columnspan=2, sticky="w", **self.pad)
        self._tooltip(
            chk_ano_mes,
            "Espera pastas de ano (2024, 2025...) contendo subpastas 'MM.AAAA'\n"
            "(ex: 01.2024, 02.2024). Gera um arquivo de saída por mês encontrado,\n"
            "nomeado 'NOME MM-AA.pdf'. Páginas fora dessa estrutura viram um\n"
            "arquivo à parte, sem data no nome."
        )

        frm_dirs = ttk.LabelFrame(self._conteudo, text=" Diretórios ")
        frm_dirs.pack(fill="x", **self.pad)

        ttk.Label(frm_dirs, text="Pasta com os PDFs (inclui subpastas):").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_dirs, textvariable=self.var_entrada, width=55).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm_dirs, text="...", width=3,
                   command=lambda: self.var_entrada.set(filedialog.askdirectory())).grid(row=0, column=2, **self.pad)
        self._botao_arquivo(frm_dirs, self.var_entrada, 0, 3)

        ttk.Label(frm_dirs, text="Pasta de Saída:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_dirs, textvariable=self.var_saida, width=55).grid(row=1, column=1, sticky="ew", **self.pad)
        ttk.Button(frm_dirs, text="...", width=3,
                   command=lambda: self.var_saida.set(filedialog.askdirectory())).grid(row=1, column=2, **self.pad)
        frm_dirs.columnconfigure(1, weight=1)

        self.btn_executar = ttk.Button(self._conteudo, text="🔍 Buscar e Recortar Páginas", command=self._iniciar_thread)
        self.btn_executar.pack(pady=8)

        self._criar_area_log(height=14, expand=True)

    def obter_config(self) -> dict:
        return {
            "nome_busca":    self.var_nome.get(),
            "entrada_busca": self._persistente(self.var_entrada),
            "saida_busca":   self.var_saida.get(),
            "limiar_busca":  int(self.var_limiar.get()),
            "modo_ocr_busca": self.var_modo_ocr.get(),
            "modo_busca_nome": self.var_modo_busca_nome.get(),
            "usar_ano_mes": self.var_usar_ano_mes.get(),
        }

    def _texto_pagina(self, page, modo_ocr: str) -> str:
        if modo_ocr == "forcar":
            pix = page.get_pixmap(dpi=150)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            return normalizar_texto(pytesseract.image_to_string(img, lang="por") or "")

        texto = (page.get_text("text") or "").strip()
        if texto:
            return normalizar_texto(texto)

        if modo_ocr == "nunca":
            return ""

        pix = page.get_pixmap(dpi=150)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        return normalizar_texto(pytesseract.image_to_string(img, lang="por") or "")

    def _nome_na_pagina(self, nome_norm: str, texto_norm: str, limiar: float):
        if nome_norm in texto_norm:
            return True, 1.0

        palavras_nome   = nome_norm.split()
        palavras_texto  = texto_norm.split()
        tam             = len(palavras_nome)
        melhor          = 0.0

        for i in range(max(1, len(palavras_texto) - tam + 1)):
            janela = " ".join(palavras_texto[i : i + tam])
            taxa   = difflib.SequenceMatcher(None, nome_norm, janela).ratio()
            if taxa > melhor:
                melhor = taxa
            if melhor >= 1.0:
                break

        return melhor >= limiar, melhor

    def _caminho_unico(self, pasta: str, nome: str) -> str:
        candidato = os.path.join(pasta, nome)
        base, ext = os.path.splitext(candidato)
        contador  = 2
        while os.path.exists(candidato):
            candidato = f"{base} ({contador}){ext}"
            contador += 1
        return candidato

    @staticmethod
    def _extrair_ano_mes_pasta(pdf_path: str, pasta_raiz: str):
        """Procura, entre pasta_raiz e o arquivo, uma pasta no formato 'MM.AAAA'
        (ex: '02.2024') e devolve (mes, ano_curto) como ('02','24'), ou
        (None, None) se a estrutura não bater com esse padrão."""
        rel = os.path.relpath(pdf_path, pasta_raiz)
        partes = rel.split(os.sep)[:-1]  # ignora o nome do arquivo em si
        for parte in partes:
            m = re.match(r'^(\d{1,2})\.(\d{4})$', parte.strip())
            if m:
                mes = m.group(1).zfill(2)
                ano_curto = m.group(2)[-2:]
                return mes, ano_curto
        return None, None

    def _processar(self):
        nome_busca = self.var_nome.get().strip()
        pasta_ent, _unico = resolver_origem(self.var_entrada.get())
        pasta_sai  = self.var_saida.get().strip()
        limiar     = max(0.5, min(1.0, int(self.var_limiar.get()) / 100))
        modo_ocr   = self.var_modo_ocr.get()

        if not nome_busca:
            self._log("❌ Digite o nome do funcionário a buscar.")
            return
        if not os.path.isdir(pasta_ent):
            self._log("❌ Pasta de entrada inválida ou não encontrada.")
            return
        if not os.path.isdir(pasta_sai):
            self._log("❌ Pasta de saída inválida ou não encontrada.")
            return

        pdfs = sorted(
            os.path.join(raiz, f)
            for raiz, _subpastas, arquivos in os.walk(pasta_ent)
            for f in arquivos
            if f.lower().endswith(".pdf") and (_unico is None or (os.path.normpath(raiz) == os.path.normpath(pasta_ent) and f == _unico))
        )
        if not pdfs:
            self._log("❌ Nenhum PDF encontrado na pasta de entrada (nem nas subpastas).")
            return

        nome_norm = normalizar_texto(nome_busca)
        modo_busca_nome = self.var_modo_busca_nome.get()
        usar_ano_mes = self.var_usar_ano_mes.get()

        self.btn_executar.config(state="disabled")
        docs_por_periodo = {}  # (mes, ano_curto) ou None -> fitz.Document
        try:
            self._log(
                f"🔍 Buscando '{nome_busca}' em {len(pdfs)} arquivo(s)  "
                f"(limiar {int(limiar * 100)}%  |  OCR: "
                f"{'forçado sempre' if modo_ocr == 'forcar' else 'nunca (só texto direto)' if modo_ocr == 'nunca' else 'automático'})...\n"
            )

            total_encontradas  = 0
            copiados_direto_ct = 0

            for num_pdf, pdf_path in enumerate(pdfs, 1):
                if self._cancelado():
                    self._log("⏹ Operação cancelada pelo usuário.")
                    return
                self._set_status(f"Arquivo {num_pdf}/{len(pdfs)}")
                nome_arq = os.path.relpath(pdf_path, pasta_ent)

                mes, ano_curto = (None, None)
                if usar_ano_mes:
                    mes, ano_curto = self._extrair_ano_mes_pasta(pdf_path, pasta_ent)

                # ── Confere o NOME do arquivo, conforme o modo escolhido ──
                # 'so_nome': só olha o nome, nunca abre o PDF.
                # 'hibrido': olha o nome primeiro; se não bater, busca no conteúdo.
                # 'conteudo': pula direto pra busca no conteúdo (comportamento normal).
                if modo_busca_nome in ("hibrido", "so_nome"):
                    nome_base_arq = normalizar_texto(os.path.splitext(os.path.basename(pdf_path))[0])
                    encontrou_nome, taxa_nome = self._nome_na_pagina(nome_norm, nome_base_arq, limiar)
                    if encontrou_nome:
                        ext = os.path.splitext(pdf_path)[1]
                        if mes:
                            nome_saida = f"{nome_arquivo_seguro(nome_busca)} {mes}.{ano_curto}{ext}"
                        else:
                            nome_saida = f"{nome_arquivo_seguro(nome_busca)}{ext}"
                        destino = self._caminho_unico(pasta_sai, nome_saida)
                        try:
                            shutil.copy2(pdf_path, destino)
                            copiados_direto_ct += 1
                            self._log(
                                f"  📎 {nome_arq}  —  nome do arquivo já bate "
                                f"({taxa_nome:.0%}) → copiado como '{os.path.basename(destino)}'"
                            )
                        except Exception as e:
                            self._log(f"  ❌ Erro ao copiar {nome_arq}: {e}")
                        continue

                    if modo_busca_nome == "so_nome":
                        self._log(f"  ➖ {nome_arq}  —  nome do arquivo não bate (PDF não foi aberto)")
                        continue

                doc      = fitz.open(pdf_path)
                achadas  = 0

                for idx in range(len(doc)):
                    if self._cancelado():
                        break
                    page       = doc.load_page(idx)
                    texto_norm = self._texto_pagina(page, modo_ocr)

                    if not texto_norm.strip():
                        continue

                    encontrou, taxa = self._nome_na_pagina(nome_norm, texto_norm, limiar)
                    if encontrou:
                        chave_periodo = (mes, ano_curto) if mes else None
                        if chave_periodo not in docs_por_periodo:
                            docs_por_periodo[chave_periodo] = fitz.open()
                        docs_por_periodo[chave_periodo].insert_pdf(doc, from_page=idx, to_page=idx)
                        achadas           += 1
                        total_encontradas += 1
                        rotulo_periodo = f"{mes}.{ano_curto}" if mes else "sem data"
                        self._log(
                            f"  ✓ {nome_arq}  —  Pág {idx + 1}  "
                            f"({taxa:.0%} correspondência)  [{rotulo_periodo}]"
                        )

                if achadas == 0:
                    self._log(f"  ➖ {nome_arq}  —  nenhuma página encontrada")

                doc.close()

            if total_encontradas == 0 and copiados_direto_ct == 0:
                self._log(f"\n⚠️ Nenhuma página com '{nome_busca}' foi encontrada em nenhum arquivo.")
                return

            resumo = []
            if docs_por_periodo:
                for chave_periodo, doc_saida in docs_por_periodo.items():
                    if chave_periodo:
                        mes, ano_curto = chave_periodo
                        nome_arquivo = f"{nome_arquivo_seguro(nome_busca)} {mes}.{ano_curto}.pdf"
                    else:
                        nome_arquivo = f"{nome_arquivo_seguro(nome_busca)}.pdf"
                    caminho_saida = self._caminho_unico(pasta_sai, nome_arquivo)
                    doc_saida.save(caminho_saida)
                    doc_saida.close()
                    self._log(f"   ✓ Gerado: {os.path.basename(caminho_saida)}")
                resumo.append(f"{total_encontradas} página(s) extraída(s) em {len(docs_por_periodo)} arquivo(s)")
            if copiados_direto_ct > 0:
                resumo.append(f"{copiados_direto_ct} arquivo(s) copiado(s) direto pelo nome")

            self._log(f"\n✨ Concluído — {' · '.join(resumo)}")

        except Exception as e:
            self._log(f"❌ Erro operacional: {e}")
        finally:
            for doc_saida in docs_por_periodo.values():
                try:
                    doc_saida.close()
                except Exception:
                    pass
            self.btn_executar.config(state="normal")



# ──────────────────────────────────────────────────────────────────────────────
#  ABA: TROCAR SUFIXO — mantém o NOME e troca só o SUFIXO ("NOME - SUFIXO.pdf")
# ──────────────────────────────────────────────────────────────────────────────
class AbaTrocarSufixo(AbaBase):
    """Para os arquivos escolhidos da pasta, troca só o que vem depois do último
    ' - ' (o sufixo), mantendo o nome. Ex.:
        MANOEL - DIVERSOS.pdf   →   MANOEL - CARTAO DE PONTO.pdf
    Tudo entra no Desfazer."""

    SUFIXOS_PADRAO = (
        "ENTREVISTA DE DESLIGAMENTO\nREGISTRO DE EMPREGADOS\nCARTAO DE PONTO\nTRCT\nCOMPROVANTE RESCISAO\n"
        "COMUNICADO DE RESCISAO\nASO\nEPI\nEXTRATO FGTS\nGUIA FGTS\nCOMPROVANTE FGTS\nAMIL\nPPP\n"
        "REQUERIMENTO DE SEGURO-DESEMPREGO\nRECIBO\nDECLARACAO MANUAL INTEGRACAO\nTELEGRAMA\nDIVERSOS")
    EXTS = (".pdf", ".jpg", ".jpeg", ".png")
    TODOS = "(todos)"
    SEM_SUFIXO = "(sem sufixo)"

    def __init__(self, parent, config, var_planilha_global=None, padrao=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        padrao = padrao or {}
        self.var_pasta  = tk.StringVar(value=config.get("pasta") or padrao.get("destino_termo", ""))
        self.var_destino = self.var_pasta                      # botão "Abrir Pasta de Destino"
        self.var_filtro = tk.StringVar(value=config.get("filtro", self.TODOS))
        self.var_novo   = tk.StringVar(value=config.get("novo_sufixo", ""))
        tipos = padrao.get("tipos") or self.SUFIXOS_PADRAO
        self._sufixos_base = [l.strip().upper() for l in tipos.splitlines() if l.strip()]
        self._todos: list = []          # [{"path","nome","suf","ext"}]
        self._itens: dict = {}          # iid da lista → item
        self._lote: list = []           # [(caminho, novo_sufixo)] da execução atual
        self._criar_layout()
        if os.path.isdir(self.var_pasta.get().strip()):
            self._carregar()

    # ── interface ────────────────────────────────────────────────────────────
    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Pasta com os arquivos ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Pasta:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_pasta, width=60).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm, text="...", width=3,
                   command=lambda: (self.var_pasta.set(filedialog.askdirectory() or self.var_pasta.get()),
                                    self._carregar())).grid(row=0, column=2, **self.pad)
        ttk.Button(frm, text="🔄 Carregar", command=self._carregar).grid(row=0, column=3, **self.pad)
        b_um = ttk.Button(frm, text="📄", width=3,
                          command=lambda: (self._escolher_arquivo_pdf(self.var_pasta), self._carregar()))
        b_um.grid(row=0, column=4, **self.pad)
        self._tooltip(b_um, "Carregar UM arquivo só nesta execução.\n"
                            "Ao fechar o programa, a pasta configurada anteriormente é restaurada.")
        frm.columnconfigure(1, weight=1)

        flista = ttk.LabelFrame(self._conteudo, text=" Arquivos (selecione os que terão o sufixo trocado) ")
        flista.pack(fill="both", expand=True, **self.pad)

        topo = ttk.Frame(flista)
        topo.pack(fill="x", padx=8, pady=(6, 2))
        ttk.Label(topo, text="Mostrar só o sufixo:").pack(side="left")
        self.cb_filtro = ttk.Combobox(topo, textvariable=self.var_filtro, state="readonly", width=30,
                                      values=[self.TODOS])
        self.cb_filtro.pack(side="left", padx=6)
        self.cb_filtro.bind("<<ComboboxSelected>>", lambda e: self._aplicar_filtro())
        ttk.Button(topo, text="Selecionar todos", command=self._sel_todos).pack(side="left", padx=4)
        ttk.Button(topo, text="Limpar seleção", command=self._sel_nenhum).pack(side="left", padx=4)
        self.lbl_sel = ttk.Label(topo, text="", foreground="#555")
        self.lbl_sel.pack(side="right")

        corpo = ttk.Frame(flista)
        corpo.pack(fill="both", expand=True, padx=8, pady=(2, 8))
        self.tree = ttk.Treeview(corpo, columns=("nome", "suf"), show="headings", height=10,
                                 selectmode="extended")
        self.tree.heading("nome", text="Nome")
        self.tree.heading("suf", text="Sufixo atual")
        self.tree.column("nome", width=esc(380), anchor="w")
        self.tree.column("suf", width=esc(220), anchor="w")
        sb = ttk.Scrollbar(corpo, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._atualizar_contagem())
        self.tree.bind("<Control-a>", lambda e: (self._sel_todos(), "break")[1])

        fnovo = ttk.LabelFrame(self._conteudo, text=" Novo sufixo ")
        fnovo.pack(fill="x", **self.pad)
        ttk.Label(fnovo, text="Trocar o sufixo dos selecionados por:").pack(side="left", padx=(8, 4), pady=8)
        self.cb_novo = ttk.Combobox(fnovo, textvariable=self.var_novo, width=36,
                                    values=self._sufixos_base)
        self.cb_novo.pack(side="left", padx=4)
        self._tooltip(self.cb_novo, "Escolha um da lista ou digite outro.\n"
                                    "Ex.: MANOEL - DIVERSOS.pdf com o sufixo CARTAO DE PONTO\n"
                                    "vira MANOEL - CARTAO DE PONTO.pdf.")
        self.btn_executar = ttk.Button(fnovo, text="🔁 Trocar sufixo dos selecionados",
                                       command=self._executar_troca)
        self.btn_executar.pack(side="left", padx=10)
        btn_rev = ttk.Button(fnovo, text="🖼 Revisar um a um…", command=self._revisar_um_a_um)
        btn_rev.pack(side="left", padx=4)
        self._tooltip(btn_rev, "Abre cada arquivo numa tela grande, com a pré-visualização do documento,\n"
                               "e você escolhe o sufixo clicando (ou digitando 1-9). Usa os selecionados da lista\n"
                               "ou, se não houver seleção, todos os que aparecem (respeita o filtro).")

        self._criar_area_log(height=8, expand=True)

    # ── lista ────────────────────────────────────────────────────────────────
    @staticmethod
    def _partir(stem):
        """'NOME - SUFIXO' → ('NOME', 'SUFIXO'); sem ' - ' → (stem, '')."""
        if " - " in stem:
            nome, suf = stem.rsplit(" - ", 1)
            return nome.strip(), suf.strip()
        return stem.strip(), ""

    def _carregar(self):
        pasta, _unico = resolver_origem(self.var_pasta.get())
        self._todos = []
        if os.path.isdir(pasta):
            for f in sorted(os.listdir(pasta), key=str.lower):
                cam = os.path.join(pasta, f)
                stem, ext = os.path.splitext(f)
                if os.path.isfile(cam) and ext.lower() in self.EXTS and (_unico is None or f == _unico):
                    nome, suf = self._partir(stem)
                    self._todos.append({"path": cam, "nome": nome, "suf": suf, "ext": ext})
        sufs = sorted({i["suf"] or self.SEM_SUFIXO for i in self._todos}, key=str.lower)
        self.cb_filtro.config(values=[self.TODOS] + sufs)
        if self.var_filtro.get() not in [self.TODOS] + sufs:
            self.var_filtro.set(self.TODOS)
        self.cb_novo.config(values=sorted(set(self._sufixos_base) | {s for s in sufs if s != self.SEM_SUFIXO},
                                          key=str.lower))
        self._aplicar_filtro()
        self._log(f"📂 {len(self._todos)} arquivo(s) em {pasta}" if os.path.isdir(pasta)
                  else "⚠️ Pasta inválida.")

    def _aplicar_filtro(self):
        filtro = self.var_filtro.get()
        self.tree.delete(*self.tree.get_children())
        self._itens = {}
        for n, it in enumerate(self._todos):
            suf = it["suf"] or self.SEM_SUFIXO
            if filtro != self.TODOS and suf != filtro:
                continue
            iid = str(n)
            self._itens[iid] = it
            self.tree.insert("", "end", iid=iid, values=(it["nome"], suf))
        self._atualizar_contagem()

    def _sel_todos(self):
        self.tree.selection_set(self.tree.get_children())

    def _sel_nenhum(self):
        self.tree.selection_remove(self.tree.selection())

    def _atualizar_contagem(self):
        self.lbl_sel.config(text=f"{len(self.tree.selection())} selecionado(s) de {len(self._itens)}")

    # ── ação ─────────────────────────────────────────────────────────────────
    def _executar_troca(self):
        if self._executando:
            return
        novo = nome_arquivo_seguro(self.var_novo.get()).strip()
        if not novo:
            messagebox.showwarning("Trocar sufixo", "Informe o novo sufixo."); return
        sel = [self._itens[i] for i in self.tree.selection() if i in self._itens]
        if not sel:
            messagebox.showwarning("Trocar sufixo", "Selecione ao menos um arquivo na lista."); return
        if not messagebox.askyesno("Trocar sufixo",
                                   f"Trocar o sufixo de {len(sel)} arquivo(s) para:\n\n   “{novo}”\n\n"
                                   "(dá para desfazer pelo botão ↩ Desfazer)"):
            return
        self._lote = [(it["path"], novo) for it in sel]
        self._iniciar_thread()

    def _processar(self):
        lote, ok, pulados, erros = list(self._lote), 0, 0, 0
        self.after(0, lambda: self.btn_executar.config(state="disabled"))
        try:
            for i, (cam, novo) in enumerate(lote, 1):
                if self._cancelado():
                    self._log("⏹ Cancelado."); break
                pasta, arq = os.path.split(cam)
                stem, ext = os.path.splitext(arq)
                nome, suf = self._partir(stem)
                if not os.path.isfile(cam):
                    self._log(f"⚠️ Não encontrado (já mudou?): {arq}"); erros += 1; continue
                if suf.casefold() == novo.casefold():
                    self._log(f"⏭ {arq} — já está com esse sufixo."); pulados += 1; continue
                alvo = os.path.join(pasta, f"{nome} - {novo}{ext}")
                n = 2
                while os.path.exists(alvo):
                    alvo = os.path.join(pasta, f"{nome} - {novo} ({n}){ext}"); n += 1
                try:
                    os.rename(cam, alvo)
                    self._log(f"✓ {arq}  →  {os.path.basename(alvo)}"); ok += 1
                except Exception as e:
                    self._log(f"❌ {arq}: {e}"); erros += 1
                self._set_status(f"{i}/{len(lote)}")
            self._log(f"\n✨ Concluído — {ok} trocado(s) · {pulados} já estavam · {erros} erro(s). "
                      "Use ↩ Desfazer se precisar voltar.")
        finally:
            self.after(0, lambda: self.btn_executar.config(state="normal"))
            self.after(0, self._carregar)

    # ── revisão um a um, com pré-visualização ────────────────────────────────
    def _revisar_um_a_um(self):
        sel = [self._itens[i] for i in self.tree.selection() if i in self._itens]
        itens = [dict(it) for it in (sel or [self._itens[i] for i in self.tree.get_children() if i in self._itens])]
        if not itens:
            messagebox.showinfo("Revisar um a um", "Carregue a pasta e/ou escolha arquivos na lista primeiro.")
            return
        sufixos = [s for s in self.cb_novo["values"] if s]
        win = tk.Toplevel(self.winfo_toplevel())
        win.title("Revisar um a um — escolha o sufixo de cada documento")
        win.geometry(f"{esc(1060)}x{esc(780)}")
        try:
            win.state("zoomed")
        except Exception:
            pass
        est = {"i": 0, "pag": 0, "doc": None, "foto": None, "desfazer": [], "job": None, "trocados": 0}

        topo = ttk.Frame(win)
        topo.pack(fill="x", padx=12, pady=(10, 2))
        lbl_arq = ttk.Label(topo, text="", font=("Segoe UI", 12, "bold"))
        lbl_arq.pack(side="left")
        lbl_prog = ttk.Label(topo, text="", style="Suave.TLabel")
        lbl_prog.pack(side="right")
        lbl_suf = ttk.Label(win, text="", style="Suave.TLabel")
        lbl_suf.pack(anchor="w", padx=12)

        rodape = ttk.Frame(win)
        rodape.pack(side="bottom", fill="x", padx=12, pady=10)
        caixa_suf = ttk.LabelFrame(win, text=" Escolha o sufixo (teclas 1 a 9 e 0 = os 10 primeiros) ")
        caixa_suf.pack(side="bottom", fill="x", padx=12, pady=4)
        barra = ttk.Frame(win)
        barra.pack(side="bottom", fill="x", padx=12)
        cv = tk.Canvas(win, bg=PALETA["canvas"], highlightthickness=0)
        cv.pack(fill="both", expand=True, padx=12, pady=6)

        def fechar_doc():
            if est["doc"] is not None:
                try:
                    est["doc"].close()
                except Exception:
                    pass
                est["doc"] = None

        def desenhar():
            est["job"] = None
            it = itens[est["i"]]
            cv.delete("all")
            largura, altura = max(cv.winfo_width(), 200), max(cv.winfo_height(), 200)
            try:
                if it["ext"].lower() == ".pdf":
                    if est["doc"] is None:
                        est["doc"] = fitz.open(it["path"])
                    n = len(est["doc"])
                    est["pag"] = max(0, min(est["pag"], n - 1))
                    pg = est["doc"][est["pag"]]
                    z = min(largura / pg.rect.width, altura / pg.rect.height)
                    pix = pg.get_pixmap(matrix=fitz.Matrix(z, z))
                    im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    lbl_pag.config(text=f"Pág {est['pag'] + 1} de {n}")
                else:
                    im = Image.open(it["path"]); im.load()
                    im.thumbnail((largura, altura))
                    lbl_pag.config(text="imagem")
                est["foto"] = ImageTk.PhotoImage(im)
                cv.create_image(largura // 2, altura // 2, image=est["foto"])
            except Exception as e:
                cv.create_text(largura // 2, altura // 2, text=f"Não consegui mostrar este arquivo:\n{e}", fill="#b00020", justify="center")

        def agendar(_e=None):
            if est["job"]:
                try:
                    win.after_cancel(est["job"])
                except Exception:
                    pass
            est["job"] = win.after(120, desenhar)

        def mostrar():
            fechar_doc()
            est["pag"] = 0
            it = itens[est["i"]]
            lbl_arq.config(text=os.path.basename(it["path"]))
            lbl_prog.config(text=f"{est['i'] + 1} de {len(itens)}   ·   {est['trocados']} trocado(s)")
            lbl_suf.config(text=f"Nome: {it['nome']}     Sufixo atual: {it['suf'] or '(nenhum)'}")
            for s, b in botoes.items():
                b.config(text=("✔ " if s.casefold() == (it["suf"] or "").casefold() else "") + rotulo_botao[s])
            agendar()

        def proximo():
            if est["i"] + 1 >= len(itens):
                fechar_doc()
                messagebox.showinfo("Revisar um a um", f"Terminou: {est['trocados']} arquivo(s) com sufixo trocado.", parent=win)
                fechar()
                return
            est["i"] += 1
            mostrar()

        def anterior():
            if est["i"] > 0:
                est["i"] -= 1
                mostrar()

        def aplicar(suf):
            suf = nome_arquivo_seguro(suf).strip()
            if not suf:
                return
            it = itens[est["i"]]
            if (it["suf"] or "").casefold() == suf.casefold():
                proximo()
                return
            fechar_doc()                                   # o Windows não renomeia arquivo aberto
            pasta, arq = os.path.split(it["path"])
            alvo = os.path.join(pasta, f"{it['nome']} - {suf}{it['ext']}")
            n = 2
            while os.path.exists(alvo):
                alvo = os.path.join(pasta, f"{it['nome']} - {suf} ({n}){it['ext']}")
                n += 1
            try:
                os.rename(it["path"], alvo)
            except Exception as e:
                messagebox.showerror("Revisar um a um", f"Não consegui renomear:\n{e}", parent=win)
                mostrar()
                return
            est["desfazer"].append((est["i"], alvo, it["path"], it["suf"]))
            self._log(f"✓ {arq}  →  {os.path.basename(alvo)}")
            it["path"], it["suf"] = alvo, suf
            est["trocados"] += 1
            proximo()

        def desfazer():
            if not est["desfazer"]:
                return
            idx, atual, antigo, suf_antigo = est["desfazer"].pop()
            fechar_doc()
            try:
                os.rename(atual, antigo)
            except Exception as e:
                messagebox.showerror("Revisar um a um", f"Não consegui desfazer:\n{e}", parent=win)
                return
            itens[idx]["path"], itens[idx]["suf"] = antigo, suf_antigo
            est["trocados"] = max(0, est["trocados"] - 1)
            est["i"] = idx
            self._log(f"↩ {os.path.basename(atual)}  →  {os.path.basename(antigo)}")
            mostrar()

        def fechar():
            fechar_doc()
            win.destroy()
            self._carregar()

        # botões de sufixo
        botoes, rotulo_botao = {}, {}
        for k, s in enumerate(sufixos):
            tecla = (str((k + 1) % 10) if k < 10 else "")
            rotulo_botao[s] = (f"[{tecla}] " if tecla else "") + s
            b = ttk.Button(caixa_suf, text=rotulo_botao[s], command=lambda s=s: aplicar(s))
            b.grid(row=k // 5, column=k % 5, sticky="we", padx=4, pady=3)
            botoes[s] = b
            if tecla:
                win.bind(tecla, lambda e, s=s: aplicar(s) if win.focus_get().winfo_class() != "TEntry" else None)
        for c in range(5):
            caixa_suf.columnconfigure(c, weight=1)

        outro = tk.StringVar()
        ttk.Label(rodape, text="Outro sufixo:").pack(side="left")
        ent = ttk.Entry(rodape, textvariable=outro, width=28)
        ent.pack(side="left", padx=6)
        ent.bind("<Return>", lambda e: (aplicar(outro.get()), outro.set("")))
        ttk.Button(rodape, text="Aplicar", command=lambda: (aplicar(outro.get()), outro.set(""))).pack(side="left")
        ttk.Button(rodape, text="Fechar", command=fechar).pack(side="right", padx=4)
        ttk.Button(rodape, text="↩ Desfazer último", command=desfazer).pack(side="right", padx=4)
        ttk.Button(rodape, text="⏭ Pular", command=proximo).pack(side="right", padx=4)
        ttk.Button(rodape, text="◀ Anterior", command=anterior).pack(side="right", padx=4)

        ttk.Button(barra, text="◀", width=3, command=lambda: (est.update(pag=est["pag"] - 1), desenhar())).pack(side="left")
        lbl_pag = ttk.Label(barra, text="", width=16, anchor="center")
        lbl_pag.pack(side="left", padx=6)
        ttk.Button(barra, text="▶", width=3, command=lambda: (est.update(pag=est["pag"] + 1), desenhar())).pack(side="left")
        ttk.Label(barra, text="  (páginas do documento)", style="Suave.TLabel").pack(side="left")

        cv.bind("<Configure>", agendar)
        win.bind("<Right>", lambda e: proximo())
        win.bind("<Left>", lambda e: anterior())
        win.protocol("WM_DELETE_WINDOW", fechar)
        win._revisor = {"aplicar": aplicar, "proximo": proximo, "desfazer": desfazer, "est": est, "itens": itens, "botoes": botoes}
        mostrar()

    def obter_config(self):
        return {"pasta": self._persistente(self.var_pasta), "filtro": self.var_filtro.get(),
                "novo_sufixo": self.var_novo.get()}



# ──────────────────────────────────────────────────────────────────────────────
#  ABA 32: REs / NOMES DO PDF  (lê o conteúdo e devolve só a lista, sem dividir nada)
# ──────────────────────────────────────────────────────────────────────────────
class AbaREsDoPDF(AbaBase):
    """Lê o PDF como se fosse dividir (N páginas por pessoa, ou trocando de pessoa quando o nome muda),
    acha o nome de cada pessoa no texto (ou OCR) e devolve a lista de códigos e/ou nomes. Não grava PDFs."""

    _LIGACAO = {"DE", "DA", "DO", "DAS", "DOS", "E"}

    def __init__(self, parent, config, var_planilha_global=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self.var_planilha = var_planilha_global if var_planilha_global is not None else tk.StringVar(value=config.get("planilha", ""))
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_modo = tk.StringVar(value=config.get("modo", "fixo"))            # fixo | auto
        self.var_paginas = tk.IntVar(value=config.get("paginas", 1))
        self.var_formato = tk.StringVar(value=config.get("formato", "re"))        # re | nome | re_nome
        self.var_unicos = tk.BooleanVar(value=config.get("unicos", False))
        self.var_ocr = tk.BooleanVar(value=config.get("ocr", True))
        self.var_tolerancia = tk.IntVar(value=config.get("tolerancia", 75))     # % das palavras do nome que precisam bater (100 = só exato)
        self.var_dpi = tk.IntVar(value=config.get("dpi", 170))                  # resolução do OCR
        self._itens = []          # [{"re","nome","paginas","arquivo","aprox"}]  na ordem do PDF
        self._texto_lista = ""
        self._criar_layout()

    # ── interface ────────────────────────────────────────────────────────────
    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" PDF ")
        frm.pack(fill="x", **self.pad)
        self._criar_linha_selecao(frm, "PDF ou pasta:", self.var_entrada, 0, unico=True)
        ttk.Label(frm, text="Com uma pasta, lê todos os PDFs dela (ordem alfabética) e junta tudo numa lista só.",
                  style="Suave.TLabel").grid(row=1, column=1, sticky="w", padx=10, pady=(0, 6))

        fm = ttk.LabelFrame(self._conteudo, text=" Como separar as pessoas ")
        fm.pack(fill="x", **self.pad)
        f1 = ttk.Frame(fm)
        f1.grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Radiobutton(f1, text="Páginas por pessoa:", value="fixo", variable=self.var_modo,
                        command=self._atualizar_modo).pack(side="left")
        self.sp_paginas = ttk.Spinbox(f1, from_=1, to=200, width=5, textvariable=self.var_paginas)
        self.sp_paginas.pack(side="left", padx=6)
        ttk.Label(f1, text="(procura o nome na 1ª página de cada grupo; se não achar, tenta as outras do grupo)",
                  style="Suave.TLabel").pack(side="left", padx=6)
        ttk.Radiobutton(fm, text="Automático: muda de pessoa quando o nome muda (páginas sem nome seguem a pessoa anterior)",
                        value="auto", variable=self.var_modo, command=self._atualizar_modo).grid(
            row=1, column=0, sticky="w", **self.pad)

        fo = ttk.LabelFrame(self._conteudo, text=" Lista que eu quero ")
        fo.pack(fill="x", **self.pad)
        f2 = ttk.Frame(fo)
        f2.pack(fill="x", padx=8, pady=(6, 2))
        for txt, val in (("Só código", "re"), ("Só Nome", "nome"), ("Código - Nome", "re_nome")):
            ttk.Radiobutton(f2, text=txt, value=val, variable=self.var_formato,
                            command=self._remontar).pack(side="left", padx=(0, 16))
        f3 = ttk.Frame(fo)
        f3.pack(fill="x", padx=8, pady=(0, 6))
        c1 = ttk.Checkbutton(f3, text="Sem repetidos", variable=self.var_unicos, command=self._remontar)
        c1.pack(side="left", padx=(0, 16))
        self._tooltip(c1, "Desligado: uma linha por grupo de páginas, na ordem do PDF (serve para colar na Divisão).\n"
                          "Ligado: cada pessoa aparece uma vez só.")
        ttk.Checkbutton(f3, text="Usar OCR em páginas escaneadas", variable=self.var_ocr).pack(side="left", padx=(0, 16))
        f4 = ttk.Frame(fo)
        f4.pack(fill="x", padx=8, pady=(0, 6))
        ttk.Label(f4, text="Tolerância do nome:").pack(side="left")
        sp_tol = ttk.Spinbox(f4, from_=50, to=100, increment=5, width=5, textvariable=self.var_tolerancia)
        sp_tol.pack(side="left", padx=(6, 2))
        ttk.Label(f4, text="%").pack(side="left", padx=(0, 6))
        self._tooltip(sp_tol, "Quanto do nome (em % das palavras) precisa ser reconhecido.\n"
                              "100 = só aceita o nome exato.  Menos = aceita nomes com palavras mal lidas pelo OCR\n"
                              "(esses saem marcados com ~ no log para você conferir).  Padrão: 75.")
        ttk.Label(f4, text="Qualidade do OCR:").pack(side="left", padx=(18, 0))
        sp_dpi = ttk.Spinbox(f4, from_=100, to=400, increment=25, width=5, textvariable=self.var_dpi)
        sp_dpi.pack(side="left", padx=(6, 2))
        ttk.Label(f4, text="DPI").pack(side="left")
        self._tooltip(sp_dpi, "Resolução usada para ler páginas escaneadas.\n"
                              "Mais alto = lê melhor letras pequenas/borradas, porém mais lento. Padrão: 170 (bom: 200–300).")
        ttk.Label(fo, text="Texto escaneado mal lido? Aumente o DPI e/ou baixe a tolerância. Muitos nomes errados? Suba a tolerância.",
                  style="Suave.TLabel").pack(anchor="w", padx=10, pady=(0, 2))
        ttk.Label(fo, text="É preciso ter a planilha de funcionários no topo da Central: o nome só é reconhecido se estiver nela.",
                  style="Suave.TLabel").pack(anchor="w", padx=10, pady=(0, 6))

        f = ttk.Frame(self._conteudo)
        f.pack(fill="x", padx=10, pady=6)
        self.btn_executar = ttk.Button(f, text="Ler PDF e listar", command=self._iniciar_thread)
        self.btn_executar.pack(side="left")
        ttk.Button(f, text="📋 Copiar lista", command=self._copiar).pack(side="left", padx=8)
        ttk.Button(f, text="💾 Salvar .txt…", command=self._salvar).pack(side="left")
        self.lbl_resumo = ttk.Label(f, text="", style="Suave.TLabel")
        self.lbl_resumo.pack(side="left", padx=10)

        fl = ttk.LabelFrame(self._conteudo, text=" Resultado (separado por vírgula, na ordem do PDF) ")
        fl.pack(fill="x", **self.pad)
        self.txt_lista = scrolledtext.ScrolledText(fl, height=12, font=("Consolas", 10))
        self.txt_lista.pack(fill="x", padx=5, pady=5)

        self._criar_area_log(height=8)
        self._atualizar_modo()

    def _atualizar_modo(self):
        self.sp_paginas.config(state="normal" if self.var_modo.get() == "fixo" else "disabled")

    def obter_config(self) -> dict:
        try:
            n = max(1, int(self.var_paginas.get()))
        except Exception:
            n = 1
        return {"entrada": self._persistente(self.var_entrada), "modo": self.var_modo.get(), "paginas": n,
                "formato": self.var_formato.get(), "unicos": self.var_unicos.get(),
                "ocr": self.var_ocr.get(), "tolerancia": self._int(self.var_tolerancia, 75),
                "dpi": self._int(self.var_dpi, 170)}

    @staticmethod
    def _int(var, padrao):
        try:
            return int(var.get())
        except Exception:
            return padrao

    # ── leitura das páginas ──────────────────────────────────────────────────
    def _texto_das_paginas(self, doc, indices, usar_ocr, dpi=170):
        """{indice: texto normalizado}. Texto direto quando existe; senão OCR (em paralelo)."""
        textos, pendentes = {}, []
        for i in indices:
            page = doc.load_page(i)
            t = (page.get_text("text") or "").strip()
            if len(t) >= 15:
                textos[i] = normalizar_texto(_normalizar_ocr(t))
            elif usar_ocr:
                pix = page.get_pixmap(dpi=dpi)
                pendentes.append((i, Image.open(io.BytesIO(pix.tobytes("png")))))
            else:
                textos[i] = ""

        def _ocr(img):
            try:
                return pytesseract.image_to_string(img, lang="por") or ""
            except Exception:
                try:
                    return pytesseract.image_to_string(img) or ""
                except Exception:
                    return ""
        if pendentes:
            with concurrent.futures.ThreadPoolExecutor(max_workers=min(4, os.cpu_count() or 2)) as ex:
                futs = {ex.submit(_ocr, img): i for i, img in pendentes}
                for fu in concurrent.futures.as_completed(futs):
                    textos[futs[fu]] = normalizar_texto(_normalizar_ocr(fu.result()))
        return textos

    def _preparar_nomes(self, base_raw):
        nome_para_re, lista = {}, []
        for re_k, nome in base_raw.items():
            n = normalizar_texto(nome)
            if not n:
                continue
            nome_para_re.setdefault(n, re_k)
        for n in nome_para_re:
            sig = [w for w in n.split() if w not in self._LIGACAO]
            lista.append((n, set(sig)))
        lista.sort(key=lambda x: len(x[0]), reverse=True)        # nomes longos primeiro
        return nome_para_re, lista

    @staticmethod
    def _palavra_parecida(w, palavras_pag):
        """True se `w` aparece na página, tolerando 1–2 letras mal lidas (palavras de 5+ letras)."""
        if w in palavras_pag:
            return True
        if len(w) < 5:
            return False
        for p in palavras_pag:
            if abs(len(p) - len(w)) <= 1 and len(p) >= 4:
                sm = difflib.SequenceMatcher(None, w, p)
                if sm.real_quick_ratio() >= 0.78 and sm.ratio() >= 0.78:
                    return True
        return False

    def _achar_nome(self, texto, nomes, tolerancia):
        """(nome_normalizado, aproximado?) ou (None, False). tolerancia = % mínimo das palavras do nome (100 = exato)."""
        if not texto:
            return None, False
        t = f" {texto} "
        for n, _sig in nomes:
            if f" {n} " in t:
                return n, False
        if tolerancia >= 100:
            return None, False
        minimo = tolerancia / 100.0
        palavras = set(texto.split())
        longas = [p for p in palavras if len(p) >= 4]
        melhor, melhor_pts = None, 0.0
        for n, sig in nomes:
            if len(sig) < 2 or not (sig & palavras):          # exige ao menos 1 palavra idêntica (rápido)
                continue
            achadas = sum(1 for w in sig if self._palavra_parecida(w, longas if w not in palavras else palavras))
            pts = achadas / len(sig)
            if achadas >= 2 and pts >= minimo and (pts > melhor_pts or (pts == melhor_pts and melhor and len(n) > len(melhor))):
                melhor, melhor_pts = n, pts
        return melhor, melhor is not None

    # ── execução ─────────────────────────────────────────────────────────────
    def _processar(self):
        pasta, unico = resolver_origem(self.var_entrada.get())
        if not pasta or not os.path.exists(pasta):
            self._log("❌ Escolha um PDF ou uma pasta com PDFs.")
            return
        caminhos = [os.path.join(pasta, unico)] if unico else [os.path.join(pasta, n) for n in _listar_pdfs(pasta)]
        if not caminhos:
            self._log("❌ Nenhum PDF encontrado.")
            return
        planilha = self.var_planilha.get().strip()
        if not planilha or not os.path.isfile(planilha):
            self._log("❌ Defina a planilha de funcionários no topo da Central (é dela que vêm os nomes).")
            return
        try:
            base_raw = carregar_planilha_funcionarios(planilha)
        except Exception as e:
            self._log(f"❌ {e}")
            return
        nome_para_re, nomes = self._preparar_nomes(base_raw)
        nome_original = {normalizar_texto(v): v for v in base_raw.values()}
        self._log(f"📊 {len(nomes)} nomes carregados da planilha.")
        try:
            n_pag = max(1, int(self.var_paginas.get()))
        except Exception:
            n_pag = 1
        auto = self.var_modo.get() == "auto"
        usar_ocr, aprox = self.var_ocr.get(), max(50, min(100, self._int(self.var_tolerancia, 75)))
        self._dpi_ocr = max(100, min(400, self._int(self.var_dpi, 170)))

        itens = []
        for arq in caminhos:
            if self._cancelado():
                break
            self._log(f"\n📂 {os.path.basename(arq)}")
            try:
                doc = fitz.open(arq)
            except Exception as e:
                self._log(f"❌ Não abri: {e}")
                continue
            total = doc.page_count
            try:
                if auto:
                    itens += self._ler_auto(doc, arq, total, nomes, nome_para_re, nome_original, usar_ocr, aprox)
                else:
                    itens += self._ler_fixo(doc, arq, total, n_pag, nomes, nome_para_re, nome_original, usar_ocr, aprox)
            finally:
                doc.close()
        self._itens = itens
        self.after(0, self._remontar)
        reps = self._repetidos(itens)
        if reps:
            self._log(f"\n⚠ {len(reps)} pessoa(s) aparecem mais de uma vez:")
            for nome, locais in reps:
                self._log("   - " + nome + ": " + "; ".join(locais))
            resumo = "\n".join(f"• {n}  ({'; '.join(l)})" for n, l in reps[:15]) + ("\n…" if len(reps) > 15 else "")
            self.after(0, lambda: messagebox.showwarning(
                "Nome repetido", f"{len(reps)} pessoa(s) aparecem mais de uma vez:\n\n{resumo}"))
        achados = sum(1 for i in itens if i["nome"])
        self._log(f"\n✔ {len(itens)} grupo(s) lido(s): {achados} com nome identificado, {len(itens) - achados} sem nome.")

    @staticmethod
    def _repetidos(itens):
        """[(nome, ["arquivo pág. X", ...])] das pessoas que aparecem em mais de um grupo."""
        locais = {}
        for it in itens:
            if it["nome"]:
                locais.setdefault(it["nome"], []).append(f"{it['arquivo']} pág. {it['paginas']}")
        return [(n, l) for n, l in locais.items() if len(l) > 1]

    @staticmethod
    def _rotulo(idxs):
        a, b = idxs[0] + 1, idxs[-1] + 1
        return f"{a}" if a == b else f"{a}-{b}"

    def _item(self, arq, idxs, nome_norm, aprox, nome_para_re, nome_original):
        if nome_norm:
            return {"re": nome_para_re.get(nome_norm, ""), "nome": nome_original.get(nome_norm, nome_norm),
                    "paginas": self._rotulo(idxs), "arquivo": os.path.basename(arq), "aprox": aprox}
        return {"re": "", "nome": "", "paginas": self._rotulo(idxs), "arquivo": os.path.basename(arq), "aprox": False}

    def _ler_fixo(self, doc, arq, total, n, nomes, nome_para_re, nome_original, usar_ocr, aprox):
        itens = []
        grupos = [list(range(i, min(i + n, total))) for i in range(0, total, n)]
        for g, idxs in enumerate(grupos, 1):
            if self._cancelado():
                break
            self._set_status(f"Lendo grupo {g}/{len(grupos)}")
            achado, ap = None, False
            for i in idxs:                                   # 1ª página; se falhar, as outras do grupo
                texto = self._texto_das_paginas(doc, [i], usar_ocr, self._dpi_ocr)[i]
                achado, ap = self._achar_nome(texto, nomes, aprox)
                if achado:
                    break
            it = self._item(arq, idxs, achado, ap, nome_para_re, nome_original)
            itens.append(it)
            self._log_item(it)
        return itens

    def _ler_auto(self, doc, arq, total, nomes, nome_para_re, nome_original, usar_ocr, aprox):
        itens, atual = [], None            # atual = [idxs, nome_norm, aprox]
        for i in range(total):
            if self._cancelado():
                break
            self._set_status(f"Lendo página {i + 1}/{total}")
            texto = self._texto_das_paginas(doc, [i], usar_ocr, self._dpi_ocr)[i]
            achado, ap = self._achar_nome(texto, nomes, aprox)
            if atual is None:
                atual = [[i], achado, ap]
            elif achado is None or achado == atual[1]:
                atual[0].append(i)
            elif atual[1] is None:                           # ainda sem nome: o 1º nome achado batiza o grupo
                atual[0].append(i)
                atual[1], atual[2] = achado, ap
            else:
                it = self._item(arq, atual[0], atual[1], atual[2], nome_para_re, nome_original)
                itens.append(it)
                self._log_item(it)
                atual = [[i], achado, ap]
        if atual:
            it = self._item(arq, atual[0], atual[1], atual[2], nome_para_re, nome_original)
            itens.append(it)
            self._log_item(it)
        return itens

    def _log_item(self, it):
        if it["nome"]:
            marca = "~ " if it["aprox"] else "✓ "
            self._log(f"  {marca}pág. {it['paginas']} → {it['re']} - {it['nome']}" + ("   (aproximado: confira)" if it["aprox"] else ""))
        else:
            self._log(f"  ⚠ pág. {it['paginas']} → nome não identificado")

    # ── resultado ────────────────────────────────────────────────────────────
    def _linha(self, it):
        if not it["nome"]:
            return f"??? (pág. {it['paginas']})"
        fmt = self.var_formato.get()
        if fmt == "re":
            return it["re"] or it["nome"]
        if fmt == "nome":
            return it["nome"]
        return f"{it['re']} - {it['nome']}" if it["re"] else it["nome"]

    def _remontar(self):
        linhas, vistos = [], set()
        for it in self._itens:
            if self.var_unicos.get() and it["nome"]:
                if it["nome"] in vistos:
                    continue
                vistos.add(it["nome"])
            linhas.append(self._linha(it))
        self._texto_lista = ", ".join(linhas)
        self.txt_lista.delete("1.0", "end")
        self.txt_lista.insert("1.0", self._texto_lista)
        ident = [it for it in self._itens if it["nome"]]
        pessoas = len({it["nome"] for it in ident})
        sem = len(self._itens) - len(ident)
        if self._itens:
            rep = len(self._repetidos(self._itens))
            self.lbl_resumo.config(text=f"{pessoas} pessoa(s) · {len(self._itens)} grupo(s)" + (f" · {sem} sem nome" if sem else "")
                                   + (f" · ⚠ {rep} repetida(s)" if rep else ""))

    def _copiar(self):
        if not self._texto_lista:
            messagebox.showinfo("Códigos do PDF", "Leia um PDF primeiro.")
            return
        self.clipboard_clear()
        self.clipboard_append(self._texto_lista)
        self.lbl_resumo.config(text="Lista copiada para a área de transferência")

    def _salvar(self):
        if not self._texto_lista:
            messagebox.showinfo("Códigos do PDF", "Leia um PDF primeiro.")
            return
        pasta, _u = resolver_origem(self.var_entrada.get())
        caminho = filedialog.asksaveasfilename(
            defaultextension=".txt", initialfile="lista_pessoas.txt",
            initialdir=pasta if os.path.isdir(pasta) else None, filetypes=[("Texto", "*.txt")])
        if not caminho:
            return
        with open(caminho, "w", encoding="utf-8") as f:
            f.write(self._texto_lista)
        self.lbl_resumo.config(text=f"Salvo em {caminho}")


# ──────────────────────────────────────────────────────────────────────────────
#  ABA 20: LISTAR REs DOS NOMES DE PDF
# ──────────────────────────────────────────────────────────────────────────────
class AbaListarREs(AbaBase):
    PADRAO_RE = re.compile(r'^\s*(\d{1,10})\s*[-_–—−]\s*')
    PADRAO_CODIGO = re.compile(r'^\s*([0-9][\w./]*(?:[-.][\w./]+)*)\s+[-_–—−]\s+')       # ex.: “123.456.789-00 - NOME”

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self.var_pasta = tk.StringVar(value=config.get("pasta", ""))
        self.var_pasta_abrir = self.var_pasta
        self.var_salvar = tk.BooleanVar(value=config.get("salvar_txt", True))
        self._res = []
        self._criar_layout()

    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Pasta ")
        frm.pack(fill="x", **self.pad)
        self._criar_linha_selecao(frm, "Pasta com os PDFs:", self.var_pasta, 0, unico=True)
        ttk.Checkbutton(frm, text="Salvar também em lista_res.txt na própria pasta",
                        variable=self.var_salvar).grid(row=1, column=1, sticky="w", padx=10, pady=(0, 6))
        ttk.Label(self._conteudo, text="Reconhece nomes como  “1234 - FULANO.pdf”. Zeros à esquerda são ignorados.",
                  style="Suave.TLabel").pack(anchor="w", padx=12)

        f = ttk.Frame(self._conteudo)
        f.pack(fill="x", padx=10, pady=8)
        self.btn_executar = ttk.Button(f, text="Listar códigos", command=self._listar)
        self.btn_executar.pack(side="left")
        ttk.Button(f, text="📋 Copiar lista", command=self._copiar).pack(side="left", padx=8)
        self.lbl_resumo = ttk.Label(f, text="", style="Suave.TLabel")
        self.lbl_resumo.pack(side="left", padx=8)

        self._criar_area_log(height=16)

    def obter_config(self) -> dict:
        return {"pasta": self._persistente(self.var_pasta), "salvar_txt": self.var_salvar.get()}

    def _extrair_re(self, nome):
        base = os.path.splitext(nome)[0]
        m = self.PADRAO_CODIGO.match(base) or self.PADRAO_RE.match(base)      # com espaços em volta do hífen, o código inteiro vale (ex.: 123.456.789-00 - NOME)
        return m.group(1) if m else None

    def _listar(self):
        pasta, _unico = resolver_origem(self.var_pasta.get())
        if not os.path.isdir(pasta):
            messagebox.showwarning("Pasta", "Selecione uma pasta válida.")
            return
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")
        vistos, res, sem_re = set(), [], []
        for nome in [n for n in _listar_pdfs(pasta) if _unico is None or n == _unico]:
            r = self._extrair_re(nome)
            if r:
                if r.isdigit():
                    r = r.lstrip("0") or "0"
                if r not in vistos:
                    vistos.add(r)
                    res.append(r)
            else:
                sem_re.append(nome)
        self._res = sorted(res, key=lambda s: (0, int(s), s) if s.isdigit() else (1, 0, s))
        resumo = f"{len(self._res)} código(s) único(s)" + (f" · {len(sem_re)} arquivo(s) sem código" if sem_re else "")
        self.lbl_resumo.config(text=resumo)
        self._log(f"✔ {resumo}\n")
        for r in self._res:
            self._log(r)
        if sem_re:
            self._log("\n⚠ Arquivos sem código reconhecido:")
            for n in sem_re:
                self._log(f"   - {n}")
        if self.var_salvar.get() and self._res:
            saida = os.path.join(pasta, "lista_res.txt")
            try:
                with open(saida, "w", encoding="utf-8") as f:
                    f.write("\n".join(self._res))
                self._log(f"\n📄 Lista salva em: {saida}")
            except Exception as e:
                self._log(f"\n❌ Não foi possível salvar: {e}")

    def _copiar(self):
        if not self._res:
            messagebox.showinfo("Listar códigos", "Gere a lista primeiro.")
            return
        self.clipboard_clear()
        self.clipboard_append("\n".join(self._res))
        self.lbl_resumo.config(text=f"{len(self._res)} código(s) copiado(s) para a área de transferência")
