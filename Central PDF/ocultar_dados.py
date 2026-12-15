# -*- coding: utf-8 -*-
"""Achar dados a ocultar num PDF: valores (R$), nomes, nome da mãe/pai, CPF, NIT/PIS, nascimento, RG, CNPJ, telefone, e-mail
e textos digitados. Usado pela Mesa (Editor PDF) e pela ferramenta "Tarjar dados sensíveis" do Central PDF.

Só ACHA as áreas (retângulos); quem chama decide se cobre de preto ou apaga. Funciona também em páginas giradas
(o texto fica no espaço original da página; a leitura é feita como a página é VISTA e convertida de volta) e, se houver
Tesseract, em páginas escaneadas (OCR).
"""
import io
import re

import fitz

PADROES_VALORES = (
    r"R\$\s*\d{1,3}(?:\.\d{3})*(?:,\d{2})?"       # R$ 1.234,56 | R$ 1.234 | R$ 1234,56
    "\n"
    r"R\$\s*\d+(?:[.,]\d{2})?"                     # R$ 99,90 | R$ 99.90
    "\n"
    r"\b\d{1,3}(?:\.\d{3})+,\d{2}\b"              # 1.234,56 (sem R$)
    "\n"
    r"\b\d+,\d{2}\b"                               # 99,90 (sem R$)
)

# (chave, nome na tela, rótulos padrão (um por linha), tipo/valor, padrões "soltos" que valem mesmo sem rótulo)
#  tipo "nome" = palavras de nome; senão é a regex do valor que vem depois do rótulo
CAMPOS = [
    ("valores", "💲 Valores (R$)", "", None, ()),
    ("nomes", "👤 Nome", "NOME\nNOME COMPLETO\nNOME DO PACIENTE\nPACIENTE\nCLIENTE\nREQUERENTE\nRECLAMANTE\nAUTOR\n"
                        "COLABORADOR\nFUNCIONÁRIO\nBENEFICIÁRIO\nTITULAR", "nome", ()),
    ("mae", "👩 Nome da mãe / do pai", "NOME DA MÃE\nNOME DA MAE\nMÃE\nMAE\nNOME DO PAI\nPAI\nFILIAÇÃO\nFILIACAO", "nome", ()),
    ("cpf", "🪪 CPF", "CPF", r"[\d.\-*xX]{11,18}", (r"(?<!\d)\d{3}\.\d{3}\.\d{3}-\d{2}(?!\d)",)),
    ("nit", "🔢 NIT / PIS / PASEP", "NIT\nPIS\nPASEP\nPIS/PASEP\nNIT/PIS", r"[\d.\-*xX]{8,16}",
     (r"(?<!\d)\d{3}\.\d{5}\.\d{2}-\d(?!\d)",)),
    ("nasc", "📅 Data de nascimento", "DATA DE NASCIMENTO\nDATA NASCIMENTO\nDATA DE NASC.\nNASCIMENTO",
     r"\d{1,2}\s*[/.\-]\s*\d{1,2}\s*[/.\-]\s*\d{2,4}", ()),
    ("rg", "RG", "RG\nIDENTIDADE", r"[\dA-Za-z][\dA-Za-z.\-]{4,15}", ()),
    ("cnpj", "CNPJ", "CNPJ", r"[\d./\-]{14,18}", (r"(?<!\d)\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}(?!\d)",)),
    ("tel", "📞 Telefone", "TELEFONE\nCELULAR\nFONE\nTEL", r"\(?\d{2}\)?\s*9?\d{4}[\s.\-]?\d{4}", ()),
    ("email", "✉ E-mail", "E-MAIL\nEMAIL", r"[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+", (r"[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+",)),
]
# palavras que encerram um nome quando aparecem logo depois dele (ex.: “NOME: Manoel Silva CPF 123…”)
PARADAS_NOME = ("CPF", "RG", "CNPJ", "DATA", "IDADE", "SEXO", "NASCIMENTO", "ENDERECO", "ENDEREÇO", "TELEFONE",
                "MATRICULA", "MATRÍCULA", "CARGO", "RE", "EMAIL", "E-MAIL", "CEP", "ESTADO", "CIDADE",
                "NOME", "MAE", "MÃE", "PAI", "NIT", "PIS", "PASEP", "FILIACAO", "FILIAÇÃO")

CHAVES_CAMPOS = [c[0] for c in CAMPOS]


def nome_do_campo(chave: str) -> str:
    return next(c[1] for c in CAMPOS if c[0] == chave)


# ── geometria e linhas ────────────────────────────────────────────────────────
def linhas_visuais(palavras):
    """Agrupa as palavras pela posição na página (mesma linha visual, mesmo em células/blocos diferentes).
    `palavras`: dicts com text, x0, y0, x1, y1.  Devolve [{'ws': [palavras da esq. p/ dir.], 'cy', 'h'}]."""
    ordenadas = sorted(palavras, key=lambda w: ((w["y0"] + w["y1"]) / 2, w["x0"]))
    linhas = []
    for w in ordenadas:
        cy, h = (w["y0"] + w["y1"]) / 2, max(1.0, w["y1"] - w["y0"])
        for ln in reversed(linhas[-3:]):
            if abs(ln["cy"] - cy) <= 0.5 * max(h, ln["h"]):
                ln["ws"].append(w)
                ln["cy"] = (ln["cy"] * (len(ln["ws"]) - 1) + cy) / len(ln["ws"])
                ln["h"] = max(ln["h"], h)
                break
        else:
            linhas.append({"cy": cy, "h": h, "ws": [w]})
    for ln in linhas:
        ln["ws"].sort(key=lambda w: w["x0"])
    return linhas


def texto_da_linha(ws, altura):
    """Junta as palavras da linha; entre colunas bem separadas põe ' | ' (para o nome não invadir a coluna ao lado)."""
    texto, spans, ult = "", [], None
    for w in ws:
        if texto:
            texto += " | " if (ult is not None and w["x0"] - ult > 2.0 * altura) else " "
        ini = len(texto)
        texto += w["text"]
        spans.append((ini, len(texto), w))
        ult = w["x1"]
    return texto, spans


def rect_no_pdf(page, rect_visivel):
    """Retângulo medido como a página é VISTA → coordenadas do PDF (certas também em páginas giradas)."""
    r = fitz.Rect(rect_visivel) * page.derotation_matrix
    r.normalize()
    return r


def rect_de(palavras):
    return fitz.Rect(min(w["x0"] for w in palavras), min(w["y0"] for w in palavras),
                     max(w["x1"] for w in palavras), max(w["y1"] for w in palavras))


def mesclar_rects(rects):
    """Remove duplicatas óbvias e mescla retângulos que se sobrepõem/tocam."""
    if not rects:
        return []
    rects = sorted(rects, key=lambda r: (round(r.y0, 1), round(r.x0, 1)))
    merged = [rects[0]]
    for r in rects[1:]:
        last = merged[-1]
        if (r.y0 <= last.y1 + 2 and r.y1 >= last.y0 - 2 and
                r.x0 <= last.x1 + 2 and r.x1 >= last.x0 - 2):
            merged[-1] = last | r
        else:
            merged.append(r)
    return merged


class Detector:
    """O que procurar: campos ligados, rótulos de cada campo, padrões de valores (R$) e textos literais."""

    def __init__(self, campos=(), rotulos=None, padroes_valores=None, literais=()):
        self.campos = [c for c in campos if c in CHAVES_CAMPOS]
        self.rotulos = {c[0]: c[2] for c in CAMPOS}
        self.rotulos.update({k: v for k, v in (rotulos or {}).items() if k in self.rotulos})
        if padroes_valores is None:
            padroes_valores = PADROES_VALORES.splitlines()
        self.padroes_valores = [p.strip() for p in padroes_valores if p and p.strip()]
        self.literais = [t.strip() for t in literais if t and t.strip()]
        self._nome_abaixo = self._regex_nome_abaixo()

    # ── padrões ──
    def _alt_rotulos(self, chave):
        """Alternativa regex dos rótulos do campo (mais longos primeiro); '' se não houver."""
        rotulos = [l.strip() for l in self.rotulos.get(chave, "").splitlines() if l.strip()]
        if not rotulos:
            return ""
        return "|".join(re.escape(r).replace(r"\ ", r"\s+") for r in sorted(rotulos, key=len, reverse=True))

    @staticmethod
    def _token_nome():
        paradas = "|".join(re.escape(p) for p in PARADAS_NOME)
        palavra = r"[A-Za-zÀ-ÿ'’.\-]+"
        return rf"(?!(?:{paradas})\b)(?!{palavra}\s*:){palavra}"

    def _padroes_campo(self, chave):
        """Regex do campo: valor que vem depois do rótulo (grupo 'oculto'; o rótulo fica) + padrões 'soltos'."""
        _k, _nome, _rot, tipo, soltos = next(c for c in CAMPOS if c[0] == chave)
        sep = r"(?:\s*[:\-–]\s*(?:\|\s*)?|\s*\|\s*)"
        pats = []
        alt = self._alt_rotulos(chave)
        if alt and tipo:
            if tipo == "nome":
                tok = self._token_nome()
                valor = "(?P<oculto>" + tok + r"(?:\s+" + tok + r"){0,7})"
            else:
                valor = "(?P<oculto>" + tipo + ")"
            pats.append(r"(?i)(?<![\w])(?:" + alt + ")" + sep + valor)
        pats.extend(soltos)
        return pats

    def _regex_nome_abaixo(self):
        """(linha só com o rótulo, início do nome) — para quando o nome está na linha de BAIXO do rótulo."""
        ativos = [c for c in self.campos if next(x for x in CAMPOS if x[0] == c)[3] == "nome"]
        alts = [a for a in (self._alt_rotulos(c) for c in ativos) if a]
        if not alts:
            return None
        alt = "|".join(alts)
        tok = self._token_nome()
        sozinho = re.compile(r"(?i)^\W*(?:" + alt + r")\s*[:\-–]?\s*(?:\|\s*)?$")
        inicio = re.compile(r"(?i)^\s*(?P<oculto>" + tok + r"(?:\s+" + tok + r"){0,7})")
        return sozinho, inicio

    def padroes(self):
        """Valores (R$) + campos ligados + textos literais (que viram regex escapada, sem diferenciar maiúsculas/acentos)."""
        regex = list(self.padroes_valores) if "valores" in self.campos else []
        for chave in self.campos:
            if chave != "valores":
                regex += self._padroes_campo(chave)
        for texto in self.literais:
            escapado = re.escape(texto)
            if re.fullmatch(r"[A-Za-z0-9À-ÿ ]+", texto):          # só letras/números: cerca com \b (não casar "Empresa" em "Empresarial")
                regex.append(rf"(?i)\b{escapado}\b")
            else:
                regex.append(rf"(?i){escapado}")
        return regex

    def erros(self):
        """Lista de regex inválidas (texto explicando), vazia se estiver tudo certo."""
        out = []
        for p in self.padroes():
            try:
                re.compile(p)
            except re.error as e:
                out.append(f"{p}  →  {e}")
        return out

    # ── achar áreas ──
    def rects_de_palavras(self, palavras):
        """Acha, nas palavras da página (espaço VISÍVEL), tudo que casa com os padrões (e nomes na linha de baixo do rótulo)."""
        if not palavras:
            return []
        padroes = self.padroes()
        linhas = linhas_visuais(palavras)
        textos = [texto_da_linha(ln["ws"], ln["h"]) for ln in linhas]
        rects = []
        for texto, spans in textos:
            for padrao in padroes:
                try:
                    for m in re.finditer(padrao, texto):
                        ms, me = m.span("oculto") if "oculto" in m.re.groupindex else m.span()
                        cobertas = [w for (s, e, w) in spans if s < me and e > ms]
                        if cobertas:
                            rects.append(rect_de(cobertas))
                except re.error:
                    continue
        extra = self._nome_abaixo
        if extra:
            sozinho, inicio = extra
            for i, (texto, spans) in enumerate(textos):
                if i + 1 >= len(linhas) or not sozinho.match(texto.strip()):
                    continue
                rot = rect_de([w for (_s, _e, w) in spans])
                prox = linhas[i + 1]
                if prox["cy"] - linhas[i]["cy"] > 3.0 * max(prox["h"], linhas[i]["h"]):
                    continue
                ws = [w for w in prox["ws"] if w["x0"] >= rot.x0 - 6]
                if not ws:
                    continue
                t2, sp2 = texto_da_linha(ws, prox["h"])
                mm = inicio.match(t2)
                if mm and mm.group("oculto"):
                    ms, me = mm.span("oculto")
                    cobertas = [w for (s, e, w) in sp2 if s < me and e > ms]
                    if cobertas:
                        rects.append(rect_de(cobertas))
        return mesclar_rects(rects)

    def rects_texto(self, page):
        """Retângulos (coordenadas do PDF) do que foi achado na camada de texto da página."""
        palavras = []
        for w in page.get_text("words"):
            r = fitz.Rect(w[0], w[1], w[2], w[3]) * page.rotation_matrix       # espaço do PDF → como a página é vista
            r.normalize()
            palavras.append({"text": w[4], "x0": r.x0, "y0": r.y0, "x1": r.x1, "y1": r.y1})
        return [rect_no_pdf(page, r) for r in self.rects_de_palavras(palavras)]

    def rects_ocr(self, img, dpi, page, tesseract_cmd=None):
        """OCR com caixas por palavra (Tesseract); caixas da imagem → coordenadas do PDF (certo também em páginas giradas)."""
        import pytesseract
        from pytesseract import Output
        if tesseract_cmd:
            pytesseract.pytesseract.tesseract_cmd = tesseract_cmd
        try:
            data = pytesseract.image_to_data(img, lang="por", output_type=Output.DICT)
        except pytesseract.TesseractError:                                       # sem o idioma português instalado
            data = pytesseract.image_to_data(img, output_type=Output.DICT)
        escala = 72.0 / dpi
        palavras = []
        for i in range(len(data.get("text", []))):
            txt = (data["text"][i] or "").strip()
            if not txt:
                continue
            x0, y0 = data["left"][i] * escala, data["top"][i] * escala
            palavras.append({"text": txt, "x0": x0, "y0": y0,
                             "x1": x0 + data["width"][i] * escala, "y1": y0 + data["height"][i] * escala})
        return [rect_no_pdf(page, r) for r in self.rects_de_palavras(palavras)]

    def rects_da_pagina(self, page, usar_ocr=True, ocr_sempre=False, dpi=150, tesseract_cmd=None, imagem=None):
        """Tudo que deve ser ocultado na página (coordenadas do PDF, já mescladas). O OCR só roda em página sem texto digital
        (ou sempre, com `ocr_sempre`). Se o OCR falhar, levanta a exceção (quem chama avisa)."""
        rects = list(self.rects_texto(page))
        texto_util = len(re.sub(r"\W+", "", page.get_text() or ""))
        if usar_ocr and (ocr_sempre or texto_util < 40):
            if imagem is None:
                from PIL import Image
                pix = page.get_pixmap(dpi=dpi)
                imagem = Image.open(io.BytesIO(pix.tobytes("png")))
            rects.extend(self.rects_ocr(imagem, dpi, page, tesseract_cmd))
        return mesclar_rects(rects)
