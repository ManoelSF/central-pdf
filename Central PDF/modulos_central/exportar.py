# -*- coding: utf-8 -*-
"""PDF em outros formatos: imagens (PNG/JPG), texto (TXT), Word (DOCX) e Excel (XLSX)."""
import os
import re
import io
import json
import shutil
import tempfile
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog
import fitz
import pytesseract
from PIL import Image
from modulos_central.nucleo import AbaBase, nome_arquivo_seguro, resolver_lista
from modulos_central.conteudo import _tem_office, _acha_soffice

FORMATOS = (("png", "Imagens PNG"), ("jpg", "Imagens JPG"), ("txt", "Texto (.txt)"),
            ("docx", "Word (.docx)"), ("xlsx", "Excel (.xlsx)"))

_PS_PDF_WORD = r"""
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
      try { $d.SaveAs2($it.dst, 16) } finally { $d.Close($false) }
    } catch { $ok = $false; $erro = $_.Exception.Message }
    $res += [pscustomobject]@{ src = $it.src; ok = $ok; erro = $erro }
  }
} finally { if ($w) { try { $w.Quit([ref]$false) } catch {} } }          # [ref] é obrigatório: sem ele o Word não fecha
ConvertTo-Json -InputObject @($res) | Out-File -Encoding utf8 $saida
"""


def _chave_natural(caminho):
    nome = os.path.basename(caminho).lower()
    return [(0, int(t), "") if t.isdigit() else (1, 0, t) for t in re.split(r"(\d+)", nome) if t != ""]


def _paginas(texto, total):
    """'1-3, 5' → [0, 1, 2, 4] (índices). Vazio = todas. Páginas fora do documento são ignoradas."""
    texto = (texto or "").strip()
    if not texto:
        return list(range(total))
    res = []
    for tok in [t for t in re.split(r"[;,\s]+", texto) if t]:
        m = re.fullmatch(r"(\d+)(?:\s*[-–]\s*(\d+))?", tok)
        if not m:
            raise ValueError(f"Intervalo de páginas inválido: “{tok}”")
        a = int(m.group(1))
        b = int(m.group(2) or a)
        if b < a:
            a, b = b, a
        res += [p - 1 for p in range(a, b + 1) if 1 <= p <= total and (p - 1) not in res]
    return res


def _numero(s):
    """'1.234,56' → 1234.56 (só se parecer mesmo um número no padrão brasileiro; senão devolve o texto)."""
    t = (s or "").strip()
    if re.fullmatch(r"-?(0|[1-9]\d{0,2}(\.\d{3})+|[1-9]\d*)(,\d+)?", t) or re.fullmatch(r"-?0,\d+", t):
        try:
            v = float(t.replace(".", "").replace(",", "."))
            return int(v) if v.is_integer() and "," not in t else v
        except ValueError:
            pass
    return s


class AbaPDFParaOutros(AbaBase):
    """Transforma PDFs em imagens (PNG/JPG), texto, Word ou Excel."""

    EXTS_ACEITAS = (".pdf",)
    MULTI_ARQUIVOS = True

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self.var_origem = tk.StringVar(value=config.get("origem_exp", ""))
        self.var_destino = tk.StringVar(value=config.get("destino_exp", ""))
        self.var_formato = tk.StringVar(value=config.get("formato_exp", "png"))
        self.var_subpastas = tk.BooleanVar(value=config.get("subpastas_exp", False))
        self.var_paginas = tk.StringVar(value=config.get("paginas_exp", ""))
        self.var_dpi = tk.IntVar(value=config.get("dpi_exp", 150))
        self.var_qualidade = tk.IntVar(value=config.get("qualidade_exp", 85))
        self.var_marcar = tk.BooleanVar(value=config.get("marcar_exp", True))
        self.var_ocr = tk.BooleanVar(value=config.get("ocr_exp", True))
        self.var_layout = tk.BooleanVar(value=config.get("layout_exp", False))
        self.var_unica = tk.BooleanVar(value=config.get("unica_exp", False))
        self.var_numeros = tk.BooleanVar(value=config.get("numeros_exp", False))
        self._criar_layout()

    # ── interface ────────────────────────────────────────────────────────────
    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" PDFs de origem ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Pasta (ou arquivos):").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_origem, width=55).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm, text="...", width=3, command=lambda: self.var_origem.set(filedialog.askdirectory() or self.var_origem.get())).grid(row=0, column=2, **self.pad)
        self._botao_arquivos(frm, self.var_origem, 0, 3)
        ttk.Checkbutton(frm, text="Incluir subpastas", variable=self.var_subpastas).grid(row=1, column=1, sticky="w", padx=10, pady=(0, 6))
        frm.columnconfigure(1, weight=1)

        ff = ttk.LabelFrame(self._conteudo, text=" Transformar em ")
        ff.pack(fill="x", **self.pad)
        linha = ttk.Frame(ff)
        linha.pack(fill="x", padx=8, pady=6)
        for valor, rotulo in FORMATOS:
            ttk.Radiobutton(linha, text=rotulo, value=valor, variable=self.var_formato,
                            command=self._atualizar_opcoes).pack(side="left", padx=8)
        ttk.Label(ff, text="Imagens: uma por página (em uma pasta com o nome do PDF).  Texto: um .txt por PDF.  "
                           "Word e Excel: um arquivo por PDF.", style="Suave.TLabel").pack(anchor="w", padx=10, pady=(0, 6))

        fs = ttk.LabelFrame(self._conteudo, text=" Saída ")
        fs.pack(fill="x", **self.pad)
        ttk.Label(fs, text="Pasta destino:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(fs, textvariable=self.var_destino, width=55).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(fs, text="...", width=3, command=lambda: self.var_destino.set(filedialog.askdirectory() or self.var_destino.get())).grid(row=0, column=2, **self.pad)
        ttk.Label(fs, text="Deixe vazio para gravar ao lado de cada PDF. Os arquivos recebem o mesmo nome do PDF; "
                           "se já existir, vira “nome (2)”.", style="Suave.TLabel").grid(row=1, column=1, sticky="w", padx=10, pady=(0, 6))
        fs.columnconfigure(1, weight=1)

        self.fr_op = ttk.LabelFrame(self._conteudo, text=" Opções ")
        self.fr_op.pack(fill="x", **self.pad)
        self._montar_opcoes()

        self.btn_executar = ttk.Button(self._conteudo, text="Transformar", command=self._iniciar_thread)
        self.btn_executar.pack(pady=8)
        self._criar_area_log(height=10, expand=True)

    def _montar_opcoes(self):
        for w in self.fr_op.winfo_children():
            w.destroy()
        f = self.var_formato.get()
        l1 = ttk.Frame(self.fr_op)
        l1.pack(fill="x", padx=8, pady=(6, 2))
        ttk.Label(l1, text="Páginas (vazio = todas; ex.: 1-3, 7):").pack(side="left")
        if f in ("png", "jpg", "txt"):
            ttk.Entry(l1, textvariable=self.var_paginas, width=18).pack(side="left", padx=6)
        else:
            ttk.Label(l1, text="todas", style="Suave.TLabel").pack(side="left", padx=6)
        if f in ("png", "jpg"):
            l2 = ttk.Frame(self.fr_op)
            l2.pack(fill="x", padx=8, pady=2)
            ttk.Label(l2, text="Resolução:").pack(side="left")
            ttk.Spinbox(l2, from_=50, to=600, increment=25, textvariable=self.var_dpi, width=5).pack(side="left", padx=4)
            ttk.Label(l2, text="dpi  (150 = boa para tela; 300 = impressão)").pack(side="left")
            if f == "jpg":
                ttk.Label(l2, text="     Qualidade:").pack(side="left")
                ttk.Spinbox(l2, from_=30, to=100, increment=5, textvariable=self.var_qualidade, width=4).pack(side="left", padx=4)
                ttk.Label(l2, text="%").pack(side="left")
        elif f == "txt":
            ttk.Checkbutton(self.fr_op, text="Marcar o início de cada página (“--- Página 3 ---”)",
                            variable=self.var_marcar).pack(anchor="w", padx=8, pady=2)
        elif f == "docx":
            ttk.Checkbutton(self.fr_op, text="Tentar manter o layout com o Microsoft Word / LibreOffice (experimental, pode demorar; se falhar, usa o modo simples)",
                            variable=self.var_layout).pack(anchor="w", padx=8, pady=2)
            ttk.Label(self.fr_op, text="Desligado: modo simples — texto e figuras em ordem de leitura, rápido e sem depender de outro programa.",
                      style="Suave.TLabel").pack(anchor="w", padx=10)
        elif f == "xlsx":
            ttk.Checkbutton(self.fr_op, text="Juntar todas as tabelas numa única aba",
                            variable=self.var_unica).pack(anchor="w", padx=8, pady=2)
            ttk.Checkbutton(self.fr_op, text="Converter números no padrão brasileiro (1.234,56) em números do Excel",
                            variable=self.var_numeros).pack(anchor="w", padx=8, pady=2)
        if f in ("txt", "docx", "xlsx"):
            ttk.Checkbutton(self.fr_op, text="Páginas escaneadas (sem texto): reconhecer o texto por OCR",
                            variable=self.var_ocr).pack(anchor="w", padx=8, pady=(2, 6))
        else:
            ttk.Frame(self.fr_op, height=4).pack()

    def _atualizar_opcoes(self):
        self._montar_opcoes()

    def obter_config(self) -> dict:
        return {
            "origem_exp": self._persistente(self.var_origem), "destino_exp": self.var_destino.get(),
            "formato_exp": self.var_formato.get(), "subpastas_exp": self.var_subpastas.get(),
            "paginas_exp": self.var_paginas.get(), "dpi_exp": self._inteiro(self.var_dpi, 150),
            "qualidade_exp": self._inteiro(self.var_qualidade, 85), "marcar_exp": self.var_marcar.get(),
            "ocr_exp": self.var_ocr.get(), "layout_exp": self.var_layout.get(),
            "unica_exp": self.var_unica.get(), "numeros_exp": self.var_numeros.get(),
        }

    @staticmethod
    def _inteiro(var, padrao):
        try:
            return int(var.get())
        except Exception:
            return padrao

    # ── apoio ────────────────────────────────────────────────────────────────
    def _listar_pdfs(self):
        valor = self.var_origem.get().strip()
        pasta, lista = resolver_lista(valor)
        if lista is not None:
            arquivos = [p for p in lista if p.lower().endswith(".pdf")]
        elif os.path.isfile(valor):
            arquivos = [valor] if valor.lower().endswith(".pdf") else []
        elif os.path.isdir(valor):
            arquivos = []
            if self.var_subpastas.get():
                for raiz, _d, nomes in os.walk(valor):
                    arquivos += [os.path.join(raiz, f) for f in nomes if f.lower().endswith(".pdf")]
            else:
                arquivos = [os.path.join(valor, f) for f in os.listdir(valor)
                            if f.lower().endswith(".pdf") and os.path.isfile(os.path.join(valor, f))]
        else:
            arquivos = []
        return sorted(arquivos, key=_chave_natural)

    @staticmethod
    def _caminho_unico(caminho):
        base, ext = os.path.splitext(caminho)
        c, n = caminho, 2
        while os.path.exists(c):
            c = f"{base} ({n}){ext}"
            n += 1
        return c

    @staticmethod
    def _texto_ocr(pagina, dpi=200):
        pix = pagina.get_pixmap(dpi=dpi, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        try:
            return pytesseract.image_to_string(img, lang="por")
        except pytesseract.TesseractError:
            return pytesseract.image_to_string(img)

    def _texto_da_pagina(self, pagina, usar_ocr):
        """(texto, veio_do_ocr)."""
        t = pagina.get_text("text", sort=True)
        if len(t.strip()) < 20 and usar_ocr:
            try:
                return self._texto_ocr(pagina), True
            except Exception as e:
                self._log(f"     ⚠ OCR indisponível: {str(e)[:100]}")
        return t, False

    # ── conversores ──────────────────────────────────────────────────────────
    def _para_imagens(self, doc, pdf, destino, formato):
        dpi = max(50, self._inteiro(self.var_dpi, 150))
        q = min(100, max(30, self._inteiro(self.var_qualidade, 85)))
        paginas = _paginas(self.var_paginas.get(), len(doc))
        if not paginas:
            raise ValueError("nenhuma página no intervalo informado")
        nome = nome_arquivo_seguro(os.path.splitext(os.path.basename(pdf))[0])
        pasta = destino if len(paginas) == 1 else os.path.join(destino, nome)
        os.makedirs(pasta, exist_ok=True)
        for k, i in enumerate(paginas, 1):
            if self._cancelado():
                break
            pix = doc[i].get_pixmap(dpi=dpi, alpha=False)
            arq = f"{nome}.{formato}" if len(paginas) == 1 else f"{nome}_pag_{i + 1:03d}.{formato}"
            saida = self._caminho_unico(os.path.join(pasta, arq))
            if formato == "jpg":
                pix.save(saida, jpg_quality=q)
            else:
                pix.save(saida)
        self._log(f"  ✓ {os.path.basename(pdf)}  →  {len(paginas)} imagem(ns) {formato.upper()}"
                  + ("" if len(paginas) == 1 else f" em “{os.path.basename(pasta)}”"))

    def _para_txt(self, doc, pdf, destino):
        paginas = _paginas(self.var_paginas.get(), len(doc))
        partes, ocr = [], 0
        for i in paginas:
            t, via_ocr = self._texto_da_pagina(doc[i], self.var_ocr.get())
            ocr += via_ocr
            partes.append((f"--- Página {i + 1} ---\n" if self.var_marcar.get() else "") + t.strip() + "\n")
        saida = self._caminho_unico(os.path.join(destino, os.path.splitext(os.path.basename(pdf))[0] + ".txt"))
        with open(saida, "w", encoding="utf-8-sig") as f:
            f.write("\n".join(partes))
        self._log(f"  ✓ {os.path.basename(pdf)}  →  {os.path.basename(saida)}  ({len(paginas)} pág."
                  + (f", {ocr} por OCR" if ocr else "") + ")")

    def _para_xlsx(self, doc, pdf, destino):
        from openpyxl import Workbook
        from openpyxl.utils import get_column_letter
        conv = _numero if self.var_numeros.get() else (lambda s: s)
        wb = Workbook()
        wb.remove(wb.active)
        unica = self.var_unica.get()
        aba_unica, n_tab, n_ocr = None, 0, 0

        def nova_aba(titulo):
            return wb.create_sheet(re.sub(r"[\[\]:*?/\\]", "-", titulo)[:31])

        def gravar(ws, linhas):
            for lin in linhas:
                ws.append([conv(c) if isinstance(c, str) else c for c in lin])

        for i, pagina in enumerate(doc):
            if self._cancelado():
                break
            try:
                tabelas = pagina.find_tables().tables
            except Exception:
                tabelas = []
            usadas = False
            for k, tb in enumerate(tabelas, 1):
                linhas = [[("" if c is None else str(c).replace("\n", " ").strip()) for c in lin] for lin in tb.extract()]
                if not any(any(c for c in lin) for lin in linhas):
                    continue
                if unica:
                    aba_unica = aba_unica or nova_aba("Tabelas")
                    gravar(aba_unica, linhas)
                    aba_unica.append([])
                else:
                    gravar(nova_aba(f"p{i + 1}" + (f"_t{k}" if len(tabelas) > 1 else "")), linhas)
                n_tab += 1
                usadas = True
            if not usadas:                       # sem tabela: o texto vai linha a linha
                t, via_ocr = self._texto_da_pagina(pagina, self.var_ocr.get())
                n_ocr += via_ocr
                linhas = [[l.strip()] for l in t.splitlines() if l.strip()]
                if linhas:
                    if unica:
                        aba_unica = aba_unica or nova_aba("Tabelas")
                        gravar(aba_unica, linhas)
                        aba_unica.append([])
                    else:
                        gravar(nova_aba(f"p{i + 1}_texto"), linhas)
        if not wb.sheetnames:
            self._log(f"  ⚠ {os.path.basename(pdf)}: nada para gravar (PDF sem texto" + ("" if self.var_ocr.get() else "; ligue o OCR") + ").")
            return False
        for ws in wb.worksheets:
            for col in ws.columns:
                tam = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(60, max(8, tam + 2))
        saida = self._caminho_unico(os.path.join(destino, os.path.splitext(os.path.basename(pdf))[0] + ".xlsx"))
        wb.save(saida)
        self._log(f"  ✓ {os.path.basename(pdf)}  →  {os.path.basename(saida)}  ({n_tab} tabela(s) em {len(wb.sheetnames)} aba(s)"
                  + (f", {n_ocr} pág. por OCR" if n_ocr else "") + ")")
        if n_tab == 0:
            self._log("     ℹ Não achei tabelas com linhas desenhadas; gravei o texto linha a linha.")
        return True

    def _docx_simples(self, doc, pdf, saida):
        from docx import Document
        from docx.shared import Inches
        d = Document()
        n_img = 0
        for i, pagina in enumerate(doc):
            if self._cancelado():
                break
            if i:
                d.add_page_break()
            blocos = [b for b in pagina.get_text("blocks", sort=True) if b[6] == 0 and b[4].strip()]
            if blocos:
                for b in blocos:
                    d.add_paragraph(re.sub(r"[ \t]*\n[ \t]*", " ", b[4].strip()))
                continue
            texto, via_ocr = self._texto_da_pagina(pagina, self.var_ocr.get())
            if texto.strip():
                for par in re.split(r"\n\s*\n", texto.strip()):
                    d.add_paragraph(re.sub(r"[ \t]*\n[ \t]*", " ", par.strip()))
            else:                                # página só com imagem: entra como figura
                pix = pagina.get_pixmap(dpi=130, alpha=False)
                d.add_picture(io.BytesIO(pix.tobytes("png")), width=Inches(6.2))
                n_img += 1
        d.save(saida)
        return n_img

    def _docx_por_word(self, pdf, destino_tmp):
        """Abre o PDF no Word (sem janela) e salva como .docx. Devolve o caminho gerado ou None."""
        if not _tem_office("Word.Application"):
            return None
        dst = os.path.join(destino_tmp, "w.docx")
        ps1, js_in, js_out = (os.path.join(destino_tmp, n) for n in ("w.ps1", "w_in.json", "w_out.json"))
        open(ps1, "w", encoding="utf-8-sig").write(_PS_PDF_WORD)
        open(js_in, "w", encoding="utf-8").write(json.dumps([{"src": pdf, "dst": dst}]))
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        antes = self._pids("WINWORD.EXE")
        proc = subprocess.Popen(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1, js_in, js_out],
                                stdout=subprocess.PIPE, stderr=subprocess.PIPE, creationflags=flags)
        try:
            try:
                proc.communicate(timeout=150)
            except subprocess.TimeoutExpired:
                proc.kill()
                self._log("     ⚠ Word demorou demais (mais de 2 min); desisti dele para este arquivo.")
                for pid in self._pids("WINWORD.EXE") - antes:        # só os Word que ESTA conversão abriu
                    subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True, creationflags=flags)
                return None
            r = json.loads(open(js_out, encoding="utf-8-sig").read() or "[]")
            if r and not r[0].get("ok") and r[0].get("erro"):
                self._log(f"     ⚠ Word: {str(r[0]['erro']).strip()[:120]}")
        except Exception as e:
            self._log(f"     ⚠ Word: {str(e)[:120]}")
        return dst if os.path.isfile(dst) else None

    @staticmethod
    def _pids(exe):
        try:
            s = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {exe}", "/FO", "CSV", "/NH"], capture_output=True, text=True,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
            return {int(l.split('","')[1]) for l in s.splitlines() if l.startswith('"') and exe.lower() in l.lower()}
        except Exception:
            return set()

    def _docx_por_libreoffice(self, pdf, destino_tmp):
        soffice = _acha_soffice()
        if not soffice:
            return None
        try:
            subprocess.run([soffice, "--headless", "--infilter=writer_pdf_import", "--convert-to", "docx:MS Word 2007 XML",
                            "--outdir", destino_tmp, pdf], capture_output=True, timeout=300,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except Exception as e:
            self._log(f"     ⚠ LibreOffice: {str(e)[:120]}")
        gerado = os.path.join(destino_tmp, os.path.splitext(os.path.basename(pdf))[0] + ".docx")
        return gerado if os.path.isfile(gerado) else None

    def _para_docx(self, doc, pdf, destino):
        saida = self._caminho_unico(os.path.join(destino, os.path.splitext(os.path.basename(pdf))[0] + ".docx"))
        texto_total = sum(len(p.get_text("text").strip()) for p in doc)
        com_texto = texto_total >= 20 * max(1, len(doc)) / 2
        metodo = ""
        if self.var_layout.get() and (com_texto or not self.var_ocr.get()):
            tmp = tempfile.mkdtemp(prefix="pdf2docx_")
            try:
                gerado = self._docx_por_word(pdf, tmp)
                metodo = "Microsoft Word"
                if not gerado:
                    gerado = self._docx_por_libreoffice(pdf, tmp)
                    metodo = "LibreOffice"
                if gerado:
                    shutil.copyfile(gerado, saida)
            finally:
                shutil.rmtree(tmp, ignore_errors=True)
        if not os.path.isfile(saida):
            n_img = self._docx_simples(doc, pdf, saida)
            metodo = "modo simples" + (f" ({n_img} página(s) como imagem)" if n_img else "")
        self._log(f"  ✓ {os.path.basename(pdf)}  →  {os.path.basename(saida)}  [{metodo}]")

    # ── execução ─────────────────────────────────────────────────────────────
    def _processar(self):
        formato = self.var_formato.get()
        destino_fixo = self.var_destino.get().strip()
        if destino_fixo and not os.path.isdir(destino_fixo):
            try:
                os.makedirs(destino_fixo, exist_ok=True)
            except Exception:
                self._log("❌ Não consegui usar a pasta de destino informada."); return
        arquivos = self._listar_pdfs()
        if not arquivos:
            self._log("⚠️ Nenhum PDF encontrado na origem."); return
        try:
            _paginas(self.var_paginas.get(), 1)
        except ValueError as e:
            self._log(f"❌ {e}"); return
        self.btn_executar.config(state="disabled")
        try:
            nome_formato = dict(FORMATOS)[formato]
            self._log(f"▶ {len(arquivos)} PDF(s)  →  {nome_formato}")
            ok = falhas = 0
            for n, pdf in enumerate(arquivos, 1):
                if self._cancelado():
                    self._log("⏹ Cancelado."); break
                self._set_status(f"{n}/{len(arquivos)}")
                destino = destino_fixo or os.path.dirname(pdf)
                try:
                    with fitz.open(pdf) as doc:
                        if doc.needs_pass:
                            raise ValueError("PDF protegido por senha")
                        if formato in ("png", "jpg"):
                            self._para_imagens(doc, pdf, destino, formato)
                        elif formato == "txt":
                            self._para_txt(doc, pdf, destino)
                        elif formato == "docx":
                            self._para_docx(doc, pdf, destino)
                        else:
                            if self._para_xlsx(doc, pdf, destino) is False:
                                falhas += 1
                                continue
                    ok += 1
                except Exception as e:
                    falhas += 1
                    self._log(f"  ❌ {os.path.basename(pdf)}: {e}")
            self._log(f"\n✨ Concluído — {ok} PDF(s) transformado(s)" + (f", {falhas} com problema" if falhas else "") + ".")
        except Exception as e:
            self._log(f"❌ Erro operacional: {e}")
        finally:
            self.btn_executar.config(state="normal")
