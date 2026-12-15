# -*- coding: utf-8 -*-
"""Ferramentas de CONTEÚDO: Imagens em PDF e Ocultar Valores."""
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
from ocultar_dados import (
    CAMPOS as CAMPOS_OCULTAR, PADROES_VALORES, PARADAS_NOME as PARADAS_NOME_OCULTAR, Detector, mesclar_rects)
from modulos_central.nucleo import (
    AbaBase, PALETA, nome_arquivo_seguro, poppler_embutido, resolver_lista)

EXTS_WORD = (".doc", ".docx", ".rtf", ".odt")
EXTS_EXCEL = (".xls", ".xlsx", ".xlsm", ".csv", ".ods")

_PS_WORD = r"""
param([string]$lista, [string]$saida)
$ErrorActionPreference = 'Stop'
$itens = Get-Content -Raw -Encoding UTF8 $lista | ConvertFrom-Json
$res = @()
$w = $null
try {
  $w = New-Object -ComObject Word.Application
  $w.Visible = $false
  $w.DisplayAlerts = 0
  foreach ($it in $itens) {
    $ok = $true; $erro = ''
    try {
      $d = $w.Documents.Open($it.src, $false, $true)
      try { $d.ExportAsFixedFormat($it.dst, 17) } finally { $d.Close($false) }
    } catch { $ok = $false; $erro = $_.Exception.Message }
    $res += [pscustomobject]@{ src = $it.src; ok = $ok; erro = $erro }
  }
} finally { if ($w) { try { $w.Quit([ref]$false) } catch {} } }          # [ref] é obrigatório: sem ele o Word NÃO fecha e fica invisível, rodando
ConvertTo-Json -InputObject @($res) | Out-File -Encoding utf8 $saida
"""

_PS_EXCEL = r"""
param([string]$lista, [string]$saida, [string]$ajustar)
$ErrorActionPreference = 'Stop'
$itens = Get-Content -Raw -Encoding UTF8 $lista | ConvertFrom-Json
$res = @()
$x = $null
try {
  $x = New-Object -ComObject Excel.Application
  $x.Visible = $false
  $x.DisplayAlerts = $false
  foreach ($it in $itens) {
    $ok = $true; $erro = ''
    try {
      $wb = $x.Workbooks.Open($it.src, 0, $true)
      try {
        if ($ajustar -eq '1') {
          foreach ($ws in $wb.Worksheets) {
            try {
              $ps = $ws.PageSetup
              $ps.Zoom = $false
              $ps.FitToPagesWide = 1
              $ps.FitToPagesTall = $false
              try { if ($ws.UsedRange.Width -gt 520) { $ps.Orientation = 2 } } catch {}
            } catch {}
          }
        }
        $wb.ExportAsFixedFormat(0, $it.dst)
      } finally { $wb.Close($false) }
    } catch { $ok = $false; $erro = $_.Exception.Message }
    $res += [pscustomobject]@{ src = $it.src; ok = $ok; erro = $erro }
  }
} finally { if ($x) { try { $x.Quit() } catch {} } }
ConvertTo-Json -InputObject @($res) | Out-File -Encoding utf8 $saida
"""


def _tem_office(progid):
    """True se o Word/Excel está instalado (Windows)."""
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid))
        return True
    except Exception:
        return False


def _acha_soffice():
    import shutil as _sh
    for c in (_sh.which("soffice"), r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if c and os.path.isfile(c):
            return c
    return ""


def converter_office_para_pdf(arquivos, pasta_tmp, excel_largura=True, log=lambda m: None, cancelado=lambda: False):
    """Converte arquivos Word/Excel em PDF (dentro de `pasta_tmp`). Usa o Microsoft Office instalado (sem janela);
    se não houver, tenta o LibreOffice. Devolve {arquivo: caminho_do_pdf ou None}."""
    import subprocess
    import json as _json
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    res = {}
    grupos = (("Word", "Word.Application", [a for a in arquivos if a.lower().endswith(EXTS_WORD)], _PS_WORD),
              ("Excel", "Excel.Application", [a for a in arquivos if a.lower().endswith(EXTS_EXCEL)], _PS_EXCEL))
    soffice = _acha_soffice()
    for nome, progid, lista, script in grupos:
        if not lista:
            continue
        pares = [(a, os.path.join(pasta_tmp, f"conv_{nome}_{i}.pdf")) for i, a in enumerate(lista)]
        pendentes = list(pares)
        if _tem_office(progid):
            log(f"   📎 Convertendo {len(lista)} arquivo(s) do {nome} (Microsoft Office)…")
            try:
                ps1 = os.path.join(pasta_tmp, f"conv_{nome}.ps1")
                js_in = os.path.join(pasta_tmp, f"conv_{nome}_in.json")
                js_out = os.path.join(pasta_tmp, f"conv_{nome}_out.json")
                open(ps1, "w", encoding="utf-8-sig").write(script)
                open(js_in, "w", encoding="utf-8").write(_json.dumps([{"src": a, "dst": d} for a, d in pares]))
                cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1, js_in, js_out]
                if nome == "Excel":
                    cmd.append("1" if excel_largura else "0")
                proc = subprocess.run(cmd, capture_output=True, timeout=120 + 60 * len(lista), creationflags=flags)
                if not os.path.isfile(js_out):                 # o PowerShell nem chegou a terminar: mostra o motivo real
                    motivo = (proc.stderr or proc.stdout or b"").decode("utf-8", "replace").strip().replace("\r", " ").replace("\n", " ")
                    raise RuntimeError(f"o PowerShell não respondeu (código {proc.returncode}). {motivo[:200]}")
                saida = _json.loads(open(js_out, encoding="utf-8-sig").read() or "[]")
                feitos = {r["src"]: r for r in saida}
                for a, d in pares:
                    r = feitos.get(a)
                    if r and r.get("ok") and os.path.isfile(d):
                        res[a] = d
                    elif r and r.get("erro"):
                        log(f"   ⚠ {os.path.basename(a)}: {str(r['erro']).strip()[:140]}")
                pendentes = [(a, d) for a, d in pares if a not in res]
            except Exception as e:
                log(f"   ⚠ Falha ao usar o {nome}: {str(e)[:140]}")
        if pendentes and soffice and not cancelado():
            log(f"   📎 Tentando o LibreOffice para {len(pendentes)} arquivo(s)…")
            for a, d in pendentes:
                try:
                    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", pasta_tmp, a],
                                   capture_output=True, timeout=240, creationflags=flags)
                    gerado = os.path.join(pasta_tmp, os.path.splitext(os.path.basename(a))[0] + ".pdf")
                    if os.path.isfile(gerado):
                        os.replace(gerado, d)
                        res[a] = d
                except Exception as e:
                    log(f"   ⚠ LibreOffice falhou em {os.path.basename(a)}: {str(e)[:100]}")
            pendentes = [(a, d) for a, d in pendentes if a not in res]
        elif pendentes and not _tem_office(progid) and not soffice:
            log(f"   ℹ Não encontrei o Microsoft {nome} nem o LibreOffice neste computador.")
        pendentes = [(a, d) for a, d in pendentes if a not in res]
        if pendentes and not cancelado():                       # plano B: monta o PDF só com bibliotecas do programa
            from modulos_central import office_simples
            log(f"   📎 Usando o modo simples (sem Office) para {len(pendentes)} arquivo(s) — confira a formatação.")
            for a, d in pendentes:
                try:
                    if nome == "Word":
                        if not a.lower().endswith(".docx"):
                            raise ValueError("o modo simples só lê .docx (salve como .docx ou instale o Word/LibreOffice)")
                        office_simples.docx_para_pdf(a, d)
                    else:
                        office_simples.planilha_para_pdf(a, d)
                    if os.path.isfile(d):
                        res[a] = d
                except Exception as e:
                    log(f"   ❌ {os.path.basename(a)}: não consegui converter ({str(e)[:140]}).")
    for a in arquivos:
        res.setdefault(a, None)
    return res


class AbaImagensParaPDF(AbaBase):
    """Converte imagens (JPG, JPEG, PNG) e documentos Word/Excel em PDF: um PDF único com todos, ou um PDF por arquivo."""

    EXTS_IMG = (".jpg", ".jpeg", ".png")
    EXTS = EXTS_IMG + EXTS_WORD + EXTS_EXCEL

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self.var_origem = tk.StringVar(value=config.get("origem_img", ""))
        self.var_destino = tk.StringVar(value=config.get("destino_img", ""))
        self.var_modo = tk.StringVar(value=config.get("modo_img", "unico"))              # unico | cada
        self.var_nome = tk.StringVar(value=config.get("nome_img", "Imagens.pdf"))
        self.var_sufixo = tk.StringVar(value=config.get("sufixo_img", ""))
        self.var_tamanho = tk.StringVar(value=config.get("tamanho_img", "imagem"))      # imagem | a4
        self.var_dpi = tk.IntVar(value=config.get("dpi_img", 150))
        self.var_margem = tk.IntVar(value=config.get("margem_img", 10))
        self.var_ordem = tk.StringVar(value=config.get("ordem_img", "nome"))            # nome | data
        self.var_subpastas = tk.BooleanVar(value=config.get("subpastas_img", False))
        self.var_comprimir = tk.BooleanVar(value=config.get("comprimir_img", False))
        self.var_qualidade = tk.IntVar(value=config.get("qualidade_img", 80))
        self.var_max_lado = tk.IntVar(value=config.get("max_lado_img", 2480))
        self.var_excel_larg = tk.BooleanVar(value=config.get("excel_largura_img", True))
        self._criar_layout()

    # ── interface ────────────────────────────────────────────────────────────
    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Imagens, Word e Excel ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Pasta (ou arquivos):").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_origem, width=55).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm, text="...", width=3, command=lambda: self.var_origem.set(filedialog.askdirectory())).grid(row=0, column=2, **self.pad)
        b = ttk.Button(frm, text="🖼", width=3, command=self._escolher_imagens)
        b.grid(row=0, column=3, **self.pad)
        self._tooltip(b, "Escolher arquivos específicos (imagens, Word ou Excel — um ou vários) só nesta execução.\n"
                         "Ao fechar o programa, a pasta configurada antes volta.")
        f2 = ttk.Frame(frm)
        f2.grid(row=1, column=1, sticky="w", padx=10)
        ttk.Checkbutton(f2, text="Incluir subpastas", variable=self.var_subpastas).pack(side="left")
        ttk.Label(f2, text="     Ordem das páginas:").pack(side="left")
        ttk.Radiobutton(f2, text="nome (1, 2, 10…)", value="nome", variable=self.var_ordem).pack(side="left", padx=6)
        ttk.Radiobutton(f2, text="data da foto/arquivo", value="data", variable=self.var_ordem).pack(side="left", padx=6)
        ttk.Label(frm, text="Aceita imagens (.jpg .jpeg .png), Word (.doc .docx .rtf .odt) e Excel (.xls .xlsx .xlsm .csv .ods).  "
                            "Word/Excel usam o Microsoft Office instalado (ou o LibreOffice); sem eles, .docx e planilhas saem pelo modo simples.",
                  style="Suave.TLabel").grid(row=2, column=1, sticky="w", padx=10, pady=(0, 2))
        ttk.Checkbutton(frm, text="Excel: caber todas as colunas na largura da página (e paisagem se for largo)",
                        variable=self.var_excel_larg).grid(row=3, column=1, sticky="w", padx=10, pady=(0, 6))
        frm.columnconfigure(1, weight=1)

        fs = ttk.LabelFrame(self._conteudo, text=" Saída ")
        fs.pack(fill="x", **self.pad)
        ttk.Label(fs, text="Pasta destino:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(fs, textvariable=self.var_destino, width=55).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(fs, text="...", width=3, command=lambda: self.var_destino.set(filedialog.askdirectory())).grid(row=0, column=2, **self.pad)
        f3 = ttk.Frame(fs)
        f3.grid(row=1, column=0, columnspan=3, sticky="w", padx=10)
        ttk.Radiobutton(f3, text="Um PDF com TODOS os arquivos", value="unico", variable=self.var_modo).pack(side="left", padx=4)
        ttk.Label(f3, text="nome:").pack(side="left", padx=(10, 2))
        ttk.Entry(f3, textvariable=self.var_nome, width=22).pack(side="left")
        f4 = ttk.Frame(fs)
        f4.grid(row=2, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 6))
        ttk.Radiobutton(f4, text="Um PDF POR arquivo (mesmo nome do arquivo)", value="cada", variable=self.var_modo).pack(side="left", padx=4)
        ttk.Label(f4, text="sufixo:").pack(side="left", padx=(10, 2))
        ttk.Entry(f4, textvariable=self.var_sufixo, width=14).pack(side="left")
        fs.columnconfigure(1, weight=1)

        fp = ttk.LabelFrame(self._conteudo, text=" Página e qualidade ")
        fp.pack(fill="x", **self.pad)
        l1 = ttk.Frame(fp); l1.pack(fill="x", padx=8, pady=(6, 2))
        ttk.Radiobutton(l1, text="Página do tamanho da imagem, a", value="imagem", variable=self.var_tamanho).pack(side="left")
        ttk.Spinbox(l1, from_=72, to=600, increment=10, textvariable=self.var_dpi, width=5).pack(side="left", padx=4)
        ttk.Label(l1, text="dpi (quanto maior o dpi, menor a página)").pack(side="left")
        l2 = ttk.Frame(fp); l2.pack(fill="x", padx=8, pady=2)
        ttk.Radiobutton(l2, text="Página A4 (imagem ajustada, orientação automática), margem de", value="a4", variable=self.var_tamanho).pack(side="left")
        ttk.Spinbox(l2, from_=0, to=50, textvariable=self.var_margem, width=4).pack(side="left", padx=4)
        ttk.Label(l2, text="mm").pack(side="left")
        l3 = ttk.Frame(fp); l3.pack(fill="x", padx=8, pady=(6, 2))
        ttk.Checkbutton(l3, text="Reduzir o tamanho do arquivo (recomprime em JPEG):  qualidade", variable=self.var_comprimir).pack(side="left")
        ttk.Spinbox(l3, from_=30, to=100, increment=5, textvariable=self.var_qualidade, width=4).pack(side="left", padx=4)
        ttk.Label(l3, text="%   ·   lado máx.").pack(side="left")
        ttk.Spinbox(l3, from_=800, to=6000, increment=100, textvariable=self.var_max_lado, width=6).pack(side="left", padx=4)
        ttk.Label(l3, text="px").pack(side="left")
        ttk.Label(fp, text="Vale só para as IMAGENS (Word/Excel mantêm o tamanho de página do próprio documento). "
                           "Fotos de celular saem sempre na posição certa. Sem reduzir, JPG/PNG entram no PDF como estão.",
                  style="Suave.TLabel").pack(anchor="w", padx=10, pady=(0, 6))

        self.btn_executar = ttk.Button(self._conteudo, text="Converter em PDF", command=self._iniciar_thread)
        self.btn_executar.pack(pady=8)
        self._criar_area_log(height=10, expand=True)

    def _escolher_imagens(self):
        arqs = filedialog.askopenfilenames(filetypes=[
            ("Imagens, Word e Excel", "*.jpg *.jpeg *.png *.doc *.docx *.rtf *.odt *.xls *.xlsx *.xlsm *.csv *.ods"),
            ("Imagens", "*.jpg *.jpeg *.png"), ("Word", "*.doc *.docx *.rtf *.odt"),
            ("Excel", "*.xls *.xlsx *.xlsm *.csv *.ods"), ("Todos", "*.*")])
        if not arqs:
            return
        atual = self.var_origem.get().strip()
        if atual and os.path.isdir(atual):
            if not hasattr(self, "_pasta_anterior"):
                self._pasta_anterior = {}
            self._pasta_anterior[str(self.var_origem)] = atual
        self.var_origem.set("|".join(arqs))

    def obter_config(self) -> dict:
        return {
            "origem_img": self._persistente(self.var_origem), "destino_img": self.var_destino.get(),
            "modo_img": self.var_modo.get(), "nome_img": self.var_nome.get(), "sufixo_img": self.var_sufixo.get(),
            "tamanho_img": self.var_tamanho.get(), "dpi_img": self._inteiro(self.var_dpi, 150),
            "margem_img": self._inteiro(self.var_margem, 10), "ordem_img": self.var_ordem.get(),
            "subpastas_img": self.var_subpastas.get(), "comprimir_img": self.var_comprimir.get(),
            "qualidade_img": self._inteiro(self.var_qualidade, 80), "max_lado_img": self._inteiro(self.var_max_lado, 2480),
            "excel_largura_img": self.var_excel_larg.get(),
        }

    @staticmethod
    def _inteiro(var, padrao):
        try:
            return int(var.get())
        except Exception:
            return padrao

    # ── lógica ───────────────────────────────────────────────────────────────
    @staticmethod
    def _chave_natural(caminho):
        """'foto2' vem antes de 'foto10'."""
        nome = os.path.basename(caminho).lower()
        return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", nome)]

    @staticmethod
    def _data_da_imagem(caminho):
        """Data em que a foto foi tirada (EXIF); se não tiver, a data de modificação do arquivo."""
        try:
            with Image.open(caminho) as im:
                v = im.getexif().get_ifd(0x8769).get(0x9003) or im.getexif().get(0x0132)
            if v:
                return str(v)
        except Exception:
            pass
        return time.strftime("%Y:%m:%d %H:%M:%S", time.localtime(os.path.getmtime(caminho)))

    def _listar_imagens(self):
        valor = self.var_origem.get().strip()
        pasta, lista = resolver_lista(valor)
        if lista is not None:
            arquivos = [p for p in lista if p.lower().endswith(self.EXTS)]
        elif os.path.isfile(valor):
            arquivos = [valor] if valor.lower().endswith(self.EXTS) else []
        elif os.path.isdir(valor):
            arquivos = []
            if self.var_subpastas.get():
                for raiz, _d, nomes in os.walk(valor):
                    arquivos += [os.path.join(raiz, f) for f in nomes if f.lower().endswith(self.EXTS)]
            else:
                arquivos = [os.path.join(valor, f) for f in os.listdir(valor)
                            if f.lower().endswith(self.EXTS) and os.path.isfile(os.path.join(valor, f))]
        else:
            arquivos = []
        if self.var_ordem.get() == "data":
            arquivos.sort(key=lambda p: (self._data_da_imagem(p), self._chave_natural(p)))
        else:
            arquivos.sort(key=self._chave_natural)
        return arquivos

    def _preparar(self, caminho, comprimir, qualidade, max_lado):
        """→ (bytes_da_imagem, largura_px, altura_px). Aplica a rotação do EXIF; só recodifica se precisar."""
        from PIL import ImageOps
        with Image.open(caminho) as im:
            orient = im.getexif().get(0x0112, 1)
            formato = im.format
            modo = im.mode
            if not comprimir and orient in (1, None) and formato in ("JPEG", "PNG") and modo in ("RGB", "RGBA", "L", "LA"):
                with open(caminho, "rb") as f:
                    return f.read(), im.width, im.height
            im2 = ImageOps.exif_transpose(im)
            if comprimir and max(im2.size) > max_lado:
                im2.thumbnail((max_lado, max_lado), Image.LANCZOS)
            tem_alfa = im2.mode in ("RGBA", "LA") or (im2.mode == "P" and "transparency" in im2.info)
            buf = io.BytesIO()
            if comprimir or not tem_alfa:
                if tem_alfa:                                # JPEG não tem transparência: fundo branco
                    im2 = im2.convert("RGBA")
                    fundo = Image.new("RGB", im2.size, (255, 255, 255))
                    fundo.paste(im2, mask=im2.split()[-1])
                    im2 = fundo
                im2.convert("RGB").save(buf, "JPEG", quality=(qualidade if comprimir else 95), optimize=True)
            else:
                im2.convert("RGBA").save(buf, "PNG")
            return buf.getvalue(), im2.width, im2.height

    def _adicionar_pagina(self, doc, dados, w_px, h_px, tamanho, dpi, margem_mm):
        if tamanho == "a4":
            largura, altura = (595.0, 842.0) if h_px >= w_px else (842.0, 595.0)       # retrato ou paisagem
            m = margem_mm * 72.0 / 25.4
            caixa_w, caixa_h = largura - 2 * m, altura - 2 * m
            esc = min(caixa_w / w_px, caixa_h / h_px)
            iw, ih = w_px * esc, h_px * esc
            x0, y0 = (largura - iw) / 2, (altura - ih) / 2
            pagina = doc.new_page(width=largura, height=altura)
            pagina.insert_image(fitz.Rect(x0, y0, x0 + iw, y0 + ih), stream=dados)
        else:
            largura, altura = w_px * 72.0 / dpi, h_px * 72.0 / dpi
            esc = min(1.0, 14000.0 / max(largura, altura, 1))                            # limite do PDF
            largura, altura = largura * esc, altura * esc
            pagina = doc.new_page(width=largura, height=altura)
            pagina.insert_image(fitz.Rect(0, 0, largura, altura), stream=dados)

    @staticmethod
    def _caminho_unico(caminho):
        base, ext = os.path.splitext(caminho)
        c, n = caminho, 2
        while os.path.exists(c):
            c = f"{base} ({n}){ext}"
            n += 1
        return c

    # ── execução ─────────────────────────────────────────────────────────────
    def _processar(self):
        destino = self.var_destino.get().strip()
        modo = self.var_modo.get()
        tamanho = self.var_tamanho.get()
        dpi = max(30, self._inteiro(self.var_dpi, 150))
        margem = max(0, self._inteiro(self.var_margem, 10))
        comprimir = self.var_comprimir.get()
        qualidade = min(100, max(10, self._inteiro(self.var_qualidade, 80)))
        max_lado = max(200, self._inteiro(self.var_max_lado, 2480))
        sufixo = nome_arquivo_seguro(self.var_sufixo.get()).strip()
        nome_unico = nome_arquivo_seguro(self.var_nome.get()).strip() or "Imagens.pdf"
        if not nome_unico.lower().endswith(".pdf"):
            nome_unico += ".pdf"
        if not os.path.isdir(destino):
            self._log("❌ Preencha a pasta de destino de forma válida."); return
        arquivos = self._listar_imagens()
        if not arquivos:
            self._log("⚠️ Nenhum arquivo aceito (imagens, Word ou Excel) encontrado na origem."); return
        self.btn_executar.config(state="disabled")
        pasta_tmp = None
        try:
            self._log(f"▶ {len(arquivos)} arquivo(s)  ·  "
                      + ("um PDF só" if modo == "unico" else "um PDF por arquivo") + "  ·  "
                      + ("A4" if tamanho == "a4" else f"tamanho da imagem a {dpi} dpi")
                      + (f"  ·  reduzindo (JPEG {qualidade}%, máx. {max_lado}px)" if comprimir else ""))
            doc_unico = fitz.open() if modo == "unico" else None
            gerados = falhas = 0
            office = [a for a in arquivos if a.lower().endswith(EXTS_WORD + EXTS_EXCEL)]
            convertidos = {}
            if office:
                import tempfile
                pasta_tmp = tempfile.mkdtemp(prefix="conv_office_")
                self._set_status("Convertendo Word/Excel…")
                convertidos = converter_office_para_pdf(office, pasta_tmp, self.var_excel_larg.get(), self._log, self._cancelado)
            for n, caminho in enumerate(arquivos, 1):
                if self._cancelado():
                    self._log("⏹ Cancelado."); break
                self._set_status(f"{n}/{len(arquivos)}")
                try:
                    if caminho in convertidos or caminho.lower().endswith(EXTS_WORD + EXTS_EXCEL):
                        pdf_conv = convertidos.get(caminho)
                        if not pdf_conv:
                            falhas += 1
                            self._log(f"  ❌ {os.path.basename(caminho)}: não foi possível converter para PDF.")
                            continue
                        with fitz.open(pdf_conv) as origem_pdf:
                            n_pag = len(origem_pdf)
                            if doc_unico is not None:
                                doc_unico.insert_pdf(origem_pdf)
                                self._log(f"  + {os.path.basename(caminho)}  ({n_pag} pág.)")
                            else:
                                saida = self._caminho_unico(os.path.join(destino, os.path.splitext(os.path.basename(caminho))[0] + sufixo + ".pdf"))
                                origem_pdf.save(saida, garbage=4, deflate=True)
                                gerados += 1
                                self._log(f"  ✓ {os.path.basename(caminho)}  →  {os.path.basename(saida)}  ({n_pag} pág.)")
                        continue
                    dados, w, h = self._preparar(caminho, comprimir, qualidade, max_lado)
                    doc = doc_unico if doc_unico is not None else fitz.open()
                    self._adicionar_pagina(doc, dados, w, h, tamanho, dpi, margem)
                    if doc_unico is None:
                        saida = self._caminho_unico(os.path.join(destino, os.path.splitext(os.path.basename(caminho))[0] + sufixo + ".pdf"))
                        doc.save(saida, garbage=4, deflate=True)
                        doc.close()
                        gerados += 1
                        self._log(f"  ✓ {os.path.basename(caminho)}  →  {os.path.basename(saida)}")
                    else:
                        self._log(f"  + {os.path.basename(caminho)}  ({w}×{h}px)")
                except Exception as e:
                    falhas += 1
                    self._log(f"  ❌ {os.path.basename(caminho)}: {e}")
            if doc_unico is not None:
                if len(doc_unico) > 0:
                    saida = self._caminho_unico(os.path.join(destino, nome_unico))
                    doc_unico.save(saida, garbage=4, deflate=True)
                    self._log(f"\n✓ PDF gerado: {saida}  ({len(doc_unico)} página(s), {os.path.getsize(saida) / 1048576:.1f} MB)")
                    gerados = 1
                doc_unico.close()
            self._log(f"\n✨ Concluído — {gerados} PDF(s) gerado(s)" + (f", {falhas} arquivo(s) com erro" if falhas else "") + ".")
        except Exception as e:
            self._log(f"❌ Erro operacional: {e}")
        finally:
            if pasta_tmp:
                shutil.rmtree(pasta_tmp, ignore_errors=True)
            self.btn_executar.config(state="normal")



class AbaOcultarValores(AbaBase):
    """
    Procura valores monetários e/ou NOMES (o que vem depois de rótulos como “NOME:”), via camada de texto
    nativa e/ou OCR, OU textos literais digitados pelo usuário, em cada página e:
      • 'Grifar'  → desenha um retângulo preto sobre o valor.
      • 'Excluir' → aplica redaction real (remove o texto/imagem por baixo,
                    cobrindo com branco), tornando o valor irrecuperável.
    """

    PADROES_DEFAULT = PADROES_VALORES
    CAMPOS = CAMPOS_OCULTAR
    PARADAS_NOME = PARADAS_NOME_OCULTAR

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}

        # campos ligados (compatível com a configuração antiga "ocultar_alvo": valores | nomes | ambos)
        if "ocultar_campos" in config:
            ativos = set(config.get("ocultar_campos") or [])
        else:
            antigo = config.get("ocultar_alvo", "valores")
            ativos = {"valores", "nomes"} if antigo == "ambos" else {antigo}
        self.var_campos = {c[0]: tk.BooleanVar(value=(c[0] in ativos)) for c in self.CAMPOS}
        self._rotulos = {c[0]: c[2] for c in self.CAMPOS}
        self._rotulos.update(config.get("ocultar_rotulos") or {})
        if config.get("ocultar_rotulos_nome"):
            self._rotulos["nomes"] = config["ocultar_rotulos_nome"]
        self._campo_aberto = "nomes"
        self.var_origem      = tk.StringVar(value=config.get("ocultar_origem", ""))
        self.var_destino     = tk.StringVar(value=config.get("ocultar_destino", ""))
        self.var_sufixo      = tk.StringVar(value=config.get("ocultar_sufixo", "_oculto"))
        self.var_dpi         = tk.IntVar(value=config.get("ocultar_dpi", 150))
        self.var_usar_ocr    = tk.BooleanVar(value=config.get("ocultar_usar_ocr", True))
        self.var_ocr_sempre  = tk.BooleanVar(value=config.get("ocultar_ocr_sempre", False))
        self.var_usar_poppler = tk.BooleanVar(value=config.get("ocultar_usar_poppler", False))
        self.var_poppler_path = tk.StringVar(value=config.get("ocultar_poppler_path", "") or poppler_embutido())
        caminhos.vincular(self.var_poppler_path, "poppler")
        self.var_modo        = tk.StringVar(value=config.get("ocultar_modo", "grifar"))   # grifar | excluir
        self.var_subpastas   = tk.BooleanVar(value=config.get("ocultar_subpastas", False))
        self.var_sobrescrever = tk.BooleanVar(value=config.get("ocultar_sobrescrever", False))
        self.var_margem      = tk.IntVar(value=config.get("ocultar_margem", 1))  # pt de folga
        # ▼ NOVO — guarda os textos literais digitados (ex: "Empresa")
        self.textos_literais_salvos = config.get("ocultar_textos_literais", "")

        self._criar_layout()

    # ── LAYOUT ───────────────────────────────────────────────────────────────
    def _criar_layout(self):
        # ---------- Entrada / Saída ----------
        frm_io = ttk.LabelFrame(self._conteudo, text=" Entrada / Saída ")
        frm_io.pack(fill="x", **self.pad)

        ttk.Label(frm_io, text="Pasta ou arquivo de origem:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_io, textvariable=self.var_origem, width=55).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm_io, text="📄", width=3,
                   command=self._escolher_arquivo_origem).grid(row=0, column=2, **self.pad)
        ttk.Button(frm_io, text="...", width=3,
                   command=lambda: self.var_origem.set(filedialog.askdirectory())).grid(row=0, column=3, **self.pad)

        ttk.Label(frm_io, text="Pasta destino:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_io, textvariable=self.var_destino, width=55).grid(row=1, column=1, sticky="ew", **self.pad)
        ttk.Button(frm_io, text="...", width=3,
                   command=lambda: self.var_destino.set(filedialog.askdirectory())).grid(row=1, column=2, **self.pad)

        ttk.Label(frm_io, text="Sufixo do arquivo de saída:").grid(row=2, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_io, textvariable=self.var_sufixo, width=20).grid(row=2, column=1, sticky="w", **self.pad)

        ttk.Checkbutton(frm_io, text="Processar subpastas recursivamente",
                        variable=self.var_subpastas).grid(row=3, column=0, columnspan=2, sticky="w", **self.pad)
        ttk.Checkbutton(frm_io, text="Sobrescrever arquivos já existentes no destino",
                        variable=self.var_sobrescrever).grid(row=4, column=0, columnspan=2, sticky="w", **self.pad)

        frm_io.columnconfigure(1, weight=1)

        # ---------- O que ocultar ----------
        frm_alvo = ttk.LabelFrame(self._conteudo, text=" O que ocultar (marque o que quiser) ")
        frm_alvo.pack(fill="x", **self.pad)
        f_ck = ttk.Frame(frm_alvo)
        f_ck.pack(fill="x", padx=6, pady=(4, 0))
        for k, campo in enumerate(self.CAMPOS):
            ttk.Checkbutton(f_ck, text=campo[1], variable=self.var_campos[campo[0]],
                            command=self._atualizar_alvo).grid(row=k // 4, column=k % 4, sticky="w", padx=10, pady=2)
        ttk.Label(frm_alvo, style="Suave.TLabel",
                  text="Campos por rótulo: o que vem DEPOIS do rótulo é ocultado e o rótulo fica.  Ex.:  NOME: Manoel  →  “Manoel” some, “NOME:” fica.\n"
                       "CPF, NIT, CNPJ e e-mail também são achados mesmo SEM rótulo (pelo formato).  Nomes terminam no fim da linha, em outro rótulo ou em número."
                  ).pack(anchor="w", padx=10, pady=(2, 0))
        f_rot = ttk.Frame(frm_alvo)
        f_rot.pack(fill="x", padx=10, pady=(4, 0))
        ttk.Label(f_rot, text="Rótulos do campo:").pack(side="left")
        self.cb_campo = ttk.Combobox(f_rot, state="readonly", width=26, values=[c[1] for c in self.CAMPOS if c[3] is not None or c[0] != "valores"])
        self.cb_campo.pack(side="left", padx=6)
        self.cb_campo.set(next(c[1] for c in self.CAMPOS if c[0] == self._campo_aberto))
        self.cb_campo.bind("<<ComboboxSelected>>", self._trocar_campo)
        ttk.Label(f_rot, text="(um por linha — edite à vontade)", style="Suave.TLabel").pack(side="left")
        self.txt_rotulos = scrolledtext.ScrolledText(frm_alvo, height=4, font=("Consolas", 10))
        self.txt_rotulos.pack(fill="x", padx=8, pady=(2, 6))
        self.txt_rotulos.insert("1.0", self._rotulos.get(self._campo_aberto, ""))

        # ---------- Detecção ----------
        frm_det = ttk.LabelFrame(self._conteudo, text=" Detecção ")
        frm_det.pack(fill="x", **self.pad)

        ttk.Label(frm_det, text="DPI (para OCR):").grid(row=0, column=0, sticky="w", **self.pad)
        sb_dpi = ttk.Spinbox(frm_det, from_=72, to=600, increment=10, textvariable=self.var_dpi, width=6)
        sb_dpi.grid(row=0, column=1, sticky="w", **self.pad)
        self._tooltip(sb_dpi, "Resolução usada para rasterizar páginas antes do OCR.\n"
                              "150 = padrão · 200–300 = melhor precisão em fonte pequena.\n"
                              "Só é usado quando o OCR está habilitado.")

        ttk.Label(frm_det, text="Margem (pt):").grid(row=0, column=2, sticky="w", padx=(20, 0), pady=5)
        sb_marg = ttk.Spinbox(frm_det, from_=0, to=10, textvariable=self.var_margem, width=4)
        sb_marg.grid(row=0, column=3, sticky="w", **self.pad)
        self._tooltip(sb_marg, "Folga aplicada ao redor de cada valor antes de grifar/excluir,\n"
                               "para garantir cobertura total dos dígitos.")

        chk_ocr = ttk.Checkbutton(
            frm_det,
            text="Usar OCR (para PDFs digitalizados / valores dentro de imagens)",
            variable=self.var_usar_ocr,
        )
        chk_ocr.grid(row=1, column=0, columnspan=4, sticky="w", **self.pad)
        self._tooltip(chk_ocr, "Quando marcado, nas páginas SEM texto digital (escaneadas) roda o Tesseract\n"
                               "com caixas por palavra para achar o que procura dentro da imagem.")
        chk_ocr2 = ttk.Checkbutton(
            frm_det, text="Rodar o OCR também nas páginas que JÁ têm texto digital (mais lento)",
            variable=self.var_ocr_sempre)
        chk_ocr2.grid(row=3, column=0, columnspan=4, sticky="w", padx=28, pady=(0, 4))
        self._tooltip(chk_ocr2, "Normalmente não precisa: se a página tem texto digital, ele é usado direto (rápido e exato).\n"
                                "Marque só se houver informação dentro de imagens em páginas que também têm texto.")

        frm_pop = ttk.Frame(frm_det)
        frm_pop.grid(row=2, column=0, columnspan=4, sticky="ew", **self.pad)
        chk_pop = ttk.Checkbutton(
            frm_pop,
            text="Renderizar com Poppler (pdf2image) para OCR",
            variable=self.var_usar_poppler,
            command=self._atualizar_estado_poppler,
        )
        chk_pop.pack(side="left")
        self._tooltip(chk_pop, "Requer 'pdf2image' + Poppler instalados.\n"
                               "Se desmarcado, usa PyMuPDF (fitz).")
        ttk.Label(frm_pop, text="Pasta do Poppler (opcional):").pack(side="left", padx=(15, 2))
        self.entry_poppler = ttk.Entry(frm_pop, textvariable=self.var_poppler_path, width=32)
        self.entry_poppler.pack(side="left", padx=2)
        ttk.Button(frm_pop, text="...", width=3,
                   command=lambda: self.var_poppler_path.set(filedialog.askdirectory())
                   ).pack(side="left", padx=2)
        self._atualizar_estado_poppler()

        # ---------- Ação ----------
        frm_acao = ttk.LabelFrame(self._conteudo, text=" Ação sobre o valor ")
        frm_acao.pack(fill="x", **self.pad)

        rb_grifar = ttk.Radiobutton(
            frm_acao, text="Grifar de preto (desenha um retângulo preto sobre o valor)",
            variable=self.var_modo, value="grifar",
        )
        rb_grifar.grid(row=0, column=0, sticky="w", padx=10, pady=(4, 0))
        self._tooltip(rb_grifar, "O texto original permanece no PDF por baixo do retângulo.\n"
                                 "Cópia visível = ocultada; mas ainda é extraível se alguém\n"
                                 "copiar o texto. Use 'Excluir' se precisar ser irreversível.")

        rb_excluir = ttk.Radiobutton(
            frm_acao, text="Excluir de verdade (redaction — remove texto/imagem por baixo)",
            variable=self.var_modo, value="excluir",
        )
        rb_excluir.grid(row=1, column=0, sticky="w", padx=10, pady=(0, 6))
        self._tooltip(rb_excluir, "Aplica 'redactions' do PyMuPDF: o texto é removido\n"
                                  "do PDF e a área é coberta por branco.\n"
                                  "Valor irrecuperável por copiar/colar.")

        # ---------- Padrões Regex ----------
        frm_pad = ttk.LabelFrame(self._conteudo, text=" Padrões Regex — para valores monetários (um por linha) ")
        frm_pad.pack(fill="both", expand=False, **self.pad)

        self.txt_padroes = scrolledtext.ScrolledText(frm_pad, height=6, font=("Consolas", 10))
        self.txt_padroes.pack(fill="both", expand=True, padx=5, pady=5)
        self.txt_padroes.insert("1.0", self.PADROES_DEFAULT)
        self._frm_padroes = frm_pad

        frm_bt_pad = ttk.Frame(frm_pad)
        frm_bt_pad.pack(fill="x", padx=5, pady=(0, 5))
        ttk.Button(frm_bt_pad, text="↺ Restaurar padrões",
                   command=self._restaurar_padroes).pack(side="left")
        ttk.Button(frm_bt_pad, text="🧪 Testar padrões no log",
                   command=self._testar_padroes).pack(side="left", padx=6)

        # ---------- Textos literais (NOVO) ----------
        frm_lit = ttk.LabelFrame(
            self._conteudo,
            text=" Textos literais para ocultar — digite o que quiser (um por linha) "
        )
        frm_lit.pack(fill="both", expand=False, **self.pad)

        ttk.Label(
            frm_lit,
            text="Ex: Empresa · Confidencial · CPF · qualquer palavra que apareça no PDF.\n"
                 "Cada linha é procurada como texto puro (não precisa saber regex).\n"
                 "Maiúsculas/minúsculas e acentos são ignorados na comparação.",
            font=("Segoe UI", 9), foreground=PALETA["suave"], justify="left"
        ).pack(anchor="w", padx=10, pady=(5, 0))

        self.txt_literais = scrolledtext.ScrolledText(frm_lit, height=5, font=("Consolas", 10))
        self.txt_literais.pack(fill="both", expand=True, padx=5, pady=5)
        self.txt_literais.insert("1.0", self.textos_literais_salvos)

        # ---------- Executar / Log ----------
        self.btn_executar = ttk.Button(
            self._conteudo, text="Ocultar / Excluir", command=self._iniciar_thread
        )
        self.btn_executar.pack(pady=5)
        self._atualizar_alvo()

        self._criar_area_log(height=16, expand=True)

    # ── HELPERS DE UI ────────────────────────────────────────────────────────
    def _escolher_arquivo_origem(self):
        arq = filedialog.askopenfilename(filetypes=[("PDF e imagens", "*.pdf *.jpg *.jpeg *.png"), ("Todos", "*.*")])
        if arq:
            self.var_origem.set(arq)

    def _atualizar_estado_poppler(self):
        estado = "normal" if self.var_usar_poppler.get() else "disabled"
        self.entry_poppler.config(state=estado)

    def _nome_do_campo(self, chave):
        return next(c[1] for c in self.CAMPOS if c[0] == chave)

    def _guardar_rotulos_atual(self):
        self._rotulos[self._campo_aberto] = self.txt_rotulos.get("1.0", "end-1c")

    def _trocar_campo(self, _e=None):
        self._guardar_rotulos_atual()
        escolhido = self.cb_campo.get()
        self._campo_aberto = next(c[0] for c in self.CAMPOS if c[1] == escolhido)
        self.txt_rotulos.delete("1.0", "end")
        self.txt_rotulos.insert("1.0", self._rotulos.get(self._campo_aberto, ""))

    def _campos_ativos(self) -> list:
        return [c[0] for c in self.CAMPOS if self.var_campos[c[0]].get()]

    def _atualizar_alvo(self):
        v = self.var_campos["valores"].get()
        self.txt_padroes.config(state="normal" if v else "disabled", bg=PALETA["campo"] if v else PALETA["campo_off"])





    def _restaurar_padroes(self):
        self.txt_padroes.delete("1.0", "end")
        self.txt_padroes.insert("1.0", self.PADROES_DEFAULT)

    def _detector(self):
        """O que procurar, a partir do que está marcado/digitado na tela (a lógica de achar mora em ocultar_dados.py)."""
        self._guardar_rotulos_atual()
        return Detector(campos=self._campos_ativos(), rotulos=self._rotulos,
                        padroes_valores=self._padroes_atuais(), literais=self._textos_literais_atuais())

    def _padroes_combinados(self) -> list:
        return self._detector().padroes()

    def _padroes_atuais(self) -> list:
        """Só os padrões regex digitados na caixa de regex."""
        return [l.strip() for l in self.txt_padroes.get("1.0", "end").splitlines() if l.strip()]

    def _textos_literais_atuais(self) -> list:
        """Textos literais digitados na nova caixa (cada linha = 1 termo)."""
        return [l.strip() for l in self.txt_literais.get("1.0", "end").splitlines() if l.strip()]


    def _testar_padroes(self):
        padroes = self._padroes_combinados()
        testes = [
            "R$ 1.234,56", "R$99,90", "1.500,00", "99,90",
            "Valor total: R$ 12.345,67 .", "sem valor",
            "Empresa XYZ Ltda", "EMPRESA", "empresa",
            "Confidencial", "texto R$ 0,01 final",
            "NOME: Manoel Silva CPF: 123.456.789-00", "Paciente - Maria de Souza", "Nome: João", "CPF: 123.456.789-00",
            "NIT: 123.45678.90-1", "Nome da mãe: BENEDITA SOUZA", "Data de nascimento: 10/05/1964", "contato@exemplo.com.br",
        ]
        self._log("🧪 Testando padrões combinados contra amostras:")
        for p in padroes:
            try:
                re.compile(p)
            except re.error as e:
                self._log(f"   ❌ Regex inválido: {p}  →  {e}")
                continue
            achados = [t for t in testes if re.search(p, t)]
            self._log(f"   ✓ {p}\n       → {achados if achados else '(nenhum)'}")

    # ── CONFIG ───────────────────────────────────────────────────────────────
    def obter_config(self) -> dict:
        return {
            "ocultar_campos":       self._campos_ativos(),
            "ocultar_rotulos":      (self._guardar_rotulos_atual() or dict(self._rotulos)),
            "ocultar_origem":       self.var_origem.get(),
            "ocultar_destino":      self.var_destino.get(),
            "ocultar_sufixo":       self.var_sufixo.get(),
            "ocultar_dpi":          int(self.var_dpi.get()),
            "ocultar_usar_ocr":     bool(self.var_usar_ocr.get()),
            "ocultar_ocr_sempre":   bool(self.var_ocr_sempre.get()),
            "ocultar_usar_poppler": bool(self.var_usar_poppler.get()),
            "ocultar_poppler_path": self.var_poppler_path.get(),
            "ocultar_modo":         self.var_modo.get(),
            "ocultar_subpastas":    bool(self.var_subpastas.get()),
            "ocultar_sobrescrever": bool(self.var_sobrescrever.get()),
            "ocultar_margem":       int(self.var_margem.get()),
            "ocultar_padroes":      self.txt_padroes.get("1.0", "end-1c"),
            "ocultar_textos_literais": self.txt_literais.get("1.0", "end-1c"),
        }









    # ── PROCESSAMENTO ────────────────────────────────────────────────────────
    def _processar(self):
        origem  = self.var_origem.get().strip()
        destino = self.var_destino.get().strip()
        sufixo  = self.var_sufixo.get()
        dpi     = max(72, min(600, int(self.var_dpi.get())))
        margem  = max(0, min(20, int(self.var_margem.get())))
        modo    = self.var_modo.get()
        usar_ocr = self.var_usar_ocr.get()
        self._det = self._detector()
        padroes = self._det.padroes()

        if not origem or not os.path.exists(origem):
            self._log("❌ Informe uma pasta ou arquivo de origem válido."); return
        if not os.path.isdir(destino):
            self._log("❌ Informe uma pasta de destino válida."); return
        if not padroes:
            self._log("❌ Nada para procurar: marque o que ocultar (e confira os rótulos) ou digite um texto literal."); return

        # Valida regex antes de começar
        for p in padroes:
            try:
                re.compile(p)
            except re.error as e:
                self._log(f"❌ Regex inválido: {p} → {e}"); return

        # Coleta de PDFs
        if os.path.isfile(origem):
            if not origem.lower().endswith(".pdf"):
                self._log("❌ O arquivo de origem não é um PDF."); return
            pdfs = [origem]
            raiz = os.path.dirname(origem)
        else:
            pdfs = []
            raiz = origem
            if self.var_subpastas.get():
                for dirpath, _, files in os.walk(origem):
                    for f in files:
                        if f.lower().endswith(".pdf"):
                            pdfs.append(os.path.join(dirpath, f))
            else:
                for f in os.listdir(origem):
                    caminho = os.path.join(origem, f)
                    if os.path.isfile(caminho) and f.lower().endswith(".pdf"):
                        pdfs.append(caminho)
            pdfs.sort()

        if not pdfs:
            self._log("⚠️ Nenhum PDF encontrado."); return

        self.btn_executar.config(state="disabled")
        try:
            self._log("▶ Ocultar: " + (", ".join(re.sub(r"^\W+", "", self._nome_do_campo(c)) for c in self._campos_ativos()) or "só textos literais"))
            self._log(f"▶ Modo: {modo.upper()}  |  DPI: {dpi}  |  OCR: {'sim' if usar_ocr else 'não'}  "
                      f"|  Poppler: {'sim' if self.var_usar_poppler.get() else 'não'}")
            self._log(f"▶ {len(pdfs)} arquivo(s) para processar.\n")

            total_arquivos = 0
            total_ocultados = 0

            for i, pdf_in in enumerate(pdfs, 1):
                if self._cancelado():
                    self._log("⏹ Cancelado pelo usuário."); return
                self._set_status(f"{i}/{len(pdfs)} — {os.path.basename(pdf_in)}")
                self._log(f"[{i}/{len(pdfs)}] 📄 {os.path.basename(pdf_in)}")

                # Caminho de saída preservando subpastas
                if self.var_subpastas.get() and os.path.isdir(origem):
                    rel = os.path.relpath(os.path.dirname(pdf_in), origem)
                    pasta_out = os.path.join(destino, rel) if rel != "." else destino
                else:
                    pasta_out = destino
                os.makedirs(pasta_out, exist_ok=True)

                base, _ = os.path.splitext(os.path.basename(pdf_in))
                pdf_out = os.path.join(pasta_out, f"{base}{sufixo}.pdf")
                if os.path.exists(pdf_out) and not self.var_sobrescrever.get():
                    self._log(f"   ⏭ Já existe: {os.path.basename(pdf_out)} — pulando.")
                    continue

                try:
                    n_ocultados = self._processar_um_pdf(
                        pdf_in, pdf_out, padroes, dpi, modo, usar_ocr, margem
                    )
                except Exception as e:
                    self._log(f"   ❌ Erro: {e}")
                    continue

                total_arquivos += 1
                total_ocultados += n_ocultados
                self._log(f"   ✓ {os.path.basename(pdf_out)}  ({n_ocultados} trecho(s) tratado(s))")

            self._log("")
            self._log(f"✨ Finalizado — {total_arquivos} arquivo(s) · "
                      f"{total_ocultados} valor(es) tratado(s).")

        except Exception as e:
            self._log(f"❌ Erro operacional crítico: {e}")
        finally:
            self.btn_executar.config(state="normal")

    def _processar_um_pdf(self, pdf_in, pdf_out, padroes, dpi, modo, usar_ocr, margem) -> int:
        doc = fitz.open(pdf_in)
        total = len(doc)

        # Se Poppler pedido, renderiza o PDF inteiro uma vez
        imagens_poppler = None
        if usar_ocr and self.var_usar_poppler.get():
            try:
                from pdf2image import convert_from_path
                poppler_path = self.var_poppler_path.get().strip() or None
                imagens_poppler = convert_from_path(
                    pdf_in, dpi=dpi, poppler_path=poppler_path
                )
                self._log(f"   🅿️ Poppler: {len(imagens_poppler)} pág. renderizada(s) @ {dpi} DPI.")
            except Exception as e:
                self._log(f"   ⚠️ Poppler falhou ({e}) — caindo para PyMuPDF.")
                imagens_poppler = None

        n_total = 0
        try:
            for idx in range(total):
                if self._cancelado():
                    break
                page = doc.load_page(idx)

                rects = []

                # 1) camada de texto nativa (sempre tentar primeiro)
                rects.extend(self._det.rects_texto(page))

                # 2) OCR: só em páginas sem texto digital suficiente (ou sempre, se a opção estiver marcada)
                texto_util = len(re.sub(r"\W+", "", page.get_text() or ""))
                if usar_ocr and (self.var_ocr_sempre.get() or texto_util < 40):
                    try:
                        if imagens_poppler is not None and idx < len(imagens_poppler):
                            img = imagens_poppler[idx]
                        else:
                            pix = page.get_pixmap(dpi=dpi)
                            img = Image.open(io.BytesIO(pix.tobytes("png")))
                        rects.extend(self._det.rects_ocr(img, dpi, page))
                    except Exception as e:
                        self._log(f"   ⚠️ OCR falhou na pág. {idx+1}: {e}")

                rects = mesclar_rects(rects)
                if not rects:
                    continue

                # Aplica margem
                rects = [
                    fitz.Rect(r.x0 - margem, r.y0 - margem, r.x1 + margem, r.y1 + margem)
                    for r in rects
                ]

                if modo == "grifar":
                    for r in rects:
                        page.draw_rect(r, color=(0, 0, 0), fill=(0, 0, 0), width=0)
                else:  # excluir
                    for r in rects:
                        page.add_redact_annot(r, fill=(1, 1, 1))
                    page.apply_redactions()

                n_total += len(rects)

            doc.save(pdf_out, garbage=4, deflate=True)
        finally:
            doc.close()

        return n_total
