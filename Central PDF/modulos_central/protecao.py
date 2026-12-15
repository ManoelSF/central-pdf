# -*- coding: utf-8 -*-
"""
protecao.py — bloquear e desbloquear PDF, Word (.docx) e Excel (.xlsx). Só a lógica; a tela fica em protecao_ui.py.

Dois jeitos de bloquear, que se combinam:
  • SENHA PARA ABRIR  — o arquivo fica criptografado: sem a senha ninguém lê.
  • BLOQUEAR A EDIÇÃO — o arquivo abre, mas não dá para alterar (PDF: não imprimir/copiar/editar, conforme escolhido;
                        Word: somente leitura; Excel: planilhas e estrutura da pasta de trabalho protegidas).

Como cada formato é tratado:
  PDF                 PyMuPDF (AES-256), sem programa externo.
  Excel, bloquear a edição / desbloquear    direto no arquivo (XML), sem o Excel. A senha é guardada do mesmo jeito que o Excel guarda
                      (SHA-512 com sal e 100 000 voltas; conferido contra um arquivo protegido pelo próprio Excel).
  Word e Excel, senha para abrir; Word, bloquear a edição / desbloquear
                      pelo Microsoft Word/Excel instalado (script do PowerShell, sem janela), como a conversão para PDF. O Word guarda a
                      senha de edição num cálculo que o programa não reproduz; usar o próprio Word evita gravar uma senha que ele recusaria.

As senhas nunca vão para o disco: o PowerShell as recebe por variável de ambiente só desse processo.
O arquivo original NUNCA é alterado: o resultado é sempre uma cópia nova.
"""
import base64
import hashlib
import json
import os
import re
import secrets
import shutil
import struct
import subprocess
import tempfile
import zipfile

import fitz
from lxml import etree

EXTENSOES = {".pdf": "pdf", ".docx": "docx", ".xlsx": "xlsx", ".doc": "docx", ".xls": "xlsx"}
LEGADOS = {".doc": ".docx", ".xls": ".xlsx"}          # formatos antigos: o Word/Excel converte para o formato novo (mais seguro) ao bloquear
ROTULO_TIPO = {"pdf": "PDF", "docx": "Word", "xlsx": "Excel"}
PERMISSOES_PDF = {                                  # o que cada caixa libera num PDF bloqueado
    "imprimir": fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ,
    "copiar": fitz.PDF_PERM_COPY,
    "editar": fitz.PDF_PERM_MODIFY | fitz.PDF_PERM_ASSEMBLE,
    "anotar": fitz.PDF_PERM_ANNOTATE | fitz.PDF_PERM_FORM,
}
TODAS_PERMISSOES = 0
for _v in PERMISSOES_PDF.values():
    TODAS_PERMISSOES |= _v
TODAS_PERMISSOES |= fitz.PDF_PERM_ACCESSIBILITY          # leitores de tela sempre podem ler (é o que a lei de acessibilidade pede)
GIROS = 100000
LIMITE_SENHA_EDICAO_WORD = 15           # o Word só usa os 15 primeiros caracteres da senha de edição (testado: liberou com 15 de uma senha de 62)


class ErroProtecao(Exception):
    """Erro que a pessoa entende (vai direto para a tela)."""


def tipo_do_arquivo(caminho):
    return EXTENSOES.get(os.path.splitext(caminho)[1].lower())


def eh_legado(caminho):
    """.doc / .xls (formato antigo)."""
    return os.path.splitext(caminho)[1].lower() in LEGADOS


def extensao_de_saida(caminho):
    """Extensão do arquivo gravado: a mesma, exceto nos formatos antigos (.doc → .docx, .xls → .xlsx)."""
    ext = os.path.splitext(caminho)[1]
    return LEGADOS.get(ext.lower(), ext)


def caminho_livre(pasta, base, sufixo, ext):
    """<pasta>\\<base><sufixo>.<ext>, sem sobrescrever nada (acrescenta ' (2)', ' (3)'…)."""
    os.makedirs(pasta, exist_ok=True)
    cand, n = os.path.join(pasta, base + sufixo + ext), 2
    while os.path.exists(cand):
        cand = os.path.join(pasta, f"{base}{sufixo} ({n}){ext}")
        n += 1
    return cand


# ══════════════════════════════════════════════════════════════════════════════
#  Situação de um arquivo (sem precisar de senha)
# ══════════════════════════════════════════════════════════════════════════════
def estado(caminho):
    """{'tipo','abrir','edicao','detalhe'}  abrir=pede senha para abrir; edicao=há restrição (de edição, cópia, impressão…)."""
    tipo = tipo_do_arquivo(caminho)
    r = {"tipo": tipo, "abrir": False, "edicao": False, "detalhe": ""}
    if tipo is None:
        r["detalhe"] = "tipo não suportado"
        return r
    if eh_legado(caminho):                       # formato antigo: só o próprio Word/Excel enxerga se há bloqueio
        r["detalhe"] = "formato antigo (vira " + extensao_de_saida(caminho) + " ao gravar)"
        return r
    try:
        if tipo == "pdf":
            with fitz.open(caminho) as d:
                if d.needs_pass:
                    r["abrir"] = True
                    r["detalhe"] = "pede senha para abrir"
                else:
                    perm = d.permissions
                    falta = [nome for nome, bit in (("imprimir", fitz.PDF_PERM_PRINT), ("copiar", fitz.PDF_PERM_COPY),
                                                    ("editar", fitz.PDF_PERM_MODIFY), ("anotar", fitz.PDF_PERM_ANNOTATE)) if not perm & bit]
                    if falta:
                        r["edicao"] = True
                        r["detalhe"] = "não permite " + ", ".join(falta)
            return r
        with open(caminho, "rb") as f:
            cab = f.read(8)
        if cab[:4] == bytes.fromhex("d0cf11e0"):             # arquivo OOXML dentro de um contêiner OLE = criptografado
            r["abrir"] = True
            r["detalhe"] = "pede senha para abrir"
            return r
        if tipo == "docx":
            with zipfile.ZipFile(caminho) as z:
                if "word/settings.xml" in z.namelist():
                    t = z.read("word/settings.xml").decode("utf-8", "replace")
                    m = re.search(r"<w:documentProtection\b[^>]*>", t)
                    g = re.search(r"<w:writeProtection\b[^>]*>", t)
                    if m and re.search(r'w:enforcement="(1|true|on)"', m.group(0)):
                        r["edicao"] = True
                        r["detalhe"] = "edição bloqueada" + (" (com senha)" if re.search(r"w:hash=", m.group(0)) else " (sem senha)")
                    elif g and re.search(r"w:(hash|hashValue)=", g.group(0)):
                        r["edicao"] = True
                        r["detalhe"] = "pede senha para modificar"
        else:
            prot = _protecoes_xlsx(caminho)
            if prot:
                r["edicao"] = True
                com = sum(1 for p in prot if p["senha"])
                r["detalhe"] = f"{len(prot)} proteção(ões) de planilha/estrutura" + (" (com senha)" if com else " (sem senha)")
    except Exception as e:                                    # arquivo estragado: diz sem derrubar a lista
        r["detalhe"] = "não consegui ler (" + str(e)[:50] + ")"
    return r


def resumo_estado(e):
    if e["tipo"] is None:
        return "—"
    partes = []
    if e["abrir"]:
        partes.append("senha para abrir")
    if e["edicao"]:
        partes.append(e["detalhe"] if not e["abrir"] else "edição bloqueada")
    if not partes:
        return e["detalhe"] or "sem bloqueio"
    return " · ".join(partes)


# ══════════════════════════════════════════════════════════════════════════════
#  PDF
# ══════════════════════════════════════════════════════════════════════════════
def bloquear_pdf(origem, destino, senha_abrir="", senha_edicao="", permitir=None):
    """`permitir`: o que continua liberado quando se bloqueia a edição ('imprimir','copiar','editar','anotar').
    None = não restringe nada (só a senha para abrir)."""
    with fitz.open(origem) as d:
        if d.needs_pass:
            raise ErroProtecao("este PDF já tem senha: use “Desbloquear” primeiro.")
        restringe = permitir is not None
        if restringe:
            perm = fitz.PDF_PERM_ACCESSIBILITY
            for chave in permitir:
                perm |= PERMISSOES_PDF[chave]
            dono = senha_edicao
            if not dono:
                raise ErroProtecao("para bloquear a edição do PDF é preciso uma senha de edição (é ela que depois libera tudo).")
            if senha_abrir and senha_abrir == dono:
                raise ErroProtecao("a senha de edição precisa ser DIFERENTE da senha para abrir (com a mesma, quem abre o PDF passa a ter todos os poderes).")
        else:
            perm = TODAS_PERMISSOES
            dono = senha_edicao or senha_abrir or secrets.token_urlsafe(18)
        if not senha_abrir and not restringe:
            raise ErroProtecao("escolha o que bloquear: a abertura, a edição ou os dois.")
        d.save(destino, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=senha_abrir or "", owner_pw=dono, permissions=perm,
               garbage=0, deflate=True)


def desbloquear_pdf(origem, destino, senha_abrir="", senha_edicao=""):
    """Tenta primeiro a senha de edição (de dono, que libera tudo) e depois a de abrir (que só abre)."""
    with fitz.open(origem) as d:
        if d.needs_pass or _restrito_pdf(d):
            r = 0
            for senha in [s for s in (senha_edicao, senha_abrir) if s] or [""]:
                r = d.authenticate(senha)
                if r in (4, 6):                                   # entrou como dono: pode tirar tudo
                    break
                if r == 2 and not _restrito_pdf(d):               # só a senha de abrir, e não há restrições a tirar
                    break
            if r == 0:
                raise ErroProtecao("senha incorreta.")
            if r == 2 and _restrito_pdf(d):                       # abriu como "usuário": ainda há restrições de dono
                raise ErroProtecao("essa senha só abre o arquivo; para tirar as restrições é preciso a senha de edição.")
        d.save(destino, encryption=fitz.PDF_ENCRYPT_NONE, garbage=0, deflate=True)


def _restrito_pdf(d):
    perm = d.permissions
    return any(not perm & b for b in (fitz.PDF_PERM_PRINT, fitz.PDF_PERM_COPY, fitz.PDF_PERM_MODIFY, fitz.PDF_PERM_ANNOTATE))


# ══════════════════════════════════════════════════════════════════════════════
#  Excel (.xlsx): proteção de planilhas e da estrutura, direto no arquivo
# ══════════════════════════════════════════════════════════════════════════════
NS_X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_DEPOIS_DE_PROTECAO_PLANILHA = (
    "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
    "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
    "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
    "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst")
_DEPOIS_DE_PROTECAO_LIVRO = ("bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize",
                             "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr",
                             "webPublishObjects", "extLst")
_ALGORITMOS = {"SHA-512": hashlib.sha512, "SHA-384": hashlib.sha384, "SHA-256": hashlib.sha256, "SHA-1": hashlib.sha1}


def hash_ooxml(senha, sal, giros=GIROS, algoritmo=hashlib.sha512):
    """Hash de senha das proteções do Excel (ISO/IEC 29500): H(sal + senha UTF-16LE), depois `giros` voltas de H(hash + contador)."""
    h = algoritmo(sal + senha.encode("utf-16-le")).digest()
    for i in range(giros):
        h = algoritmo(h + struct.pack("<I", i)).digest()
    return h


def _hash_legado(senha):
    """Senha de 16 bits do Excel antigo (atributo password="CE4B")."""
    r = 0
    for i, ch in enumerate(senha, 1):
        c = ord(ch) << i
        c = (c >> 15) | (c & 0x7FFF)
        r ^= c
    r ^= len(senha)
    r ^= 0xCE4B
    return "%04X" % r


def _q(nome):
    return "{%s}%s" % (NS_X, nome)


def _local(el):
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _inserir_antes_de(pai, novo, sucessores):
    for filho in pai:
        if _local(filho) in sucessores:
            filho.addprevious(novo)
            return
    pai.append(novo)


def _partes_planilhas(z):
    return [n for n in z.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)]


def _protecoes_xlsx(caminho):
    """[{'parte','elemento','senha':bool}] das proteções existentes (planilhas e estrutura da pasta de trabalho)."""
    achadas = []
    with zipfile.ZipFile(caminho) as z:
        if "xl/workbook.xml" in z.namelist():
            raiz = etree.fromstring(z.read("xl/workbook.xml"))
            for el in raiz.iter(_q("workbookProtection")):
                if el.get("lockStructure") in ("1", "true") or el.get("lockWindows") in ("1", "true"):
                    achadas.append({"parte": "xl/workbook.xml", "elemento": "workbookProtection",
                                    "senha": bool(el.get("workbookHashValue") or el.get("workbookPassword"))})
        for parte in _partes_planilhas(z):
            raiz = etree.fromstring(z.read(parte))
            for el in raiz.iter(_q("sheetProtection")):
                if el.get("sheet") in ("1", "true"):
                    achadas.append({"parte": parte, "elemento": "sheetProtection", "senha": bool(el.get("hashValue") or el.get("password"))})
    return achadas


def _reescrever_zip(origem, destino, trocas):
    """Copia o ZIP trocando só as partes de `trocas` {nome: bytes}; o resto (ordem, compressão, datas) fica igual."""
    with zipfile.ZipFile(origem) as zi, zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            dados = trocas.get(item.filename)
            zo.writestr(item, zi.read(item.filename) if dados is None else dados, compress_type=zipfile.ZIP_DEFLATED)


def _xml_bytes(raiz):
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


def bloquear_xlsx_edicao(origem, destino, senha):
    if _protecoes_xlsx(origem):
        raise ErroProtecao("a pasta de trabalho já tem proteção: use “Desbloquear” primeiro.")
    if not senha:
        raise ErroProtecao("informe a senha de edição.")
    trocas = {}
    with zipfile.ZipFile(origem) as z:
        raiz = etree.fromstring(z.read("xl/workbook.xml"))
        sal = secrets.token_bytes(16)
        el = etree.Element(_q("workbookProtection"))
        el.set("workbookAlgorithmName", "SHA-512")
        el.set("workbookHashValue", base64.b64encode(hash_ooxml(senha, sal)).decode())
        el.set("workbookSaltValue", base64.b64encode(sal).decode())
        el.set("workbookSpinCount", str(GIROS))
        el.set("lockStructure", "1")
        for velho in list(raiz.iter(_q("workbookProtection"))):
            velho.getparent().remove(velho)
        _inserir_antes_de(raiz, el, _DEPOIS_DE_PROTECAO_LIVRO)
        trocas["xl/workbook.xml"] = _xml_bytes(raiz)
        for parte in _partes_planilhas(z):
            raiz = etree.fromstring(z.read(parte))
            sal = secrets.token_bytes(16)
            el = etree.Element(_q("sheetProtection"))
            el.set("algorithmName", "SHA-512")
            el.set("hashValue", base64.b64encode(hash_ooxml(senha, sal)).decode())
            el.set("saltValue", base64.b64encode(sal).decode())
            el.set("spinCount", str(GIROS))
            el.set("sheet", "1")
            el.set("objects", "1")
            el.set("scenarios", "1")
            for velho in list(raiz.iter(_q("sheetProtection"))):
                velho.getparent().remove(velho)
            _inserir_antes_de(raiz, el, _DEPOIS_DE_PROTECAO_PLANILHA)
            trocas[parte] = _xml_bytes(raiz)
    _reescrever_zip(origem, destino, trocas)


def _senha_confere(el, senha, prefixo):
    """A senha digitada é a da proteção `el`? prefixo: '' (planilha) ou 'workbook' (estrutura)."""
    nome = lambda a: (prefixo + a[0].upper() + a[1:]) if prefixo else a
    valor = el.get(nome("hashValue"))
    if valor:
        algo = _ALGORITMOS.get(el.get(nome("algorithmName")) or "SHA-512")
        if algo is None:
            return False
        try:
            esperado = hash_ooxml(senha, base64.b64decode(el.get(nome("saltValue")) or ""), int(el.get(nome("spinCount")) or GIROS), algo)
            return base64.b64encode(esperado).decode() == valor
        except Exception:
            return False
    legado = el.get("workbookPassword" if prefixo else "password")
    if legado:
        return legado.upper().lstrip("0") == _hash_legado(senha).lstrip("0")
    return True                                              # protegido sem senha: qualquer um libera


def desbloquear_xlsx_edicao(origem, destino, senha):
    """Tira as proteções cuja senha confere. Devolve (tiradas, mantidas)."""
    trocas, tiradas, mantidas = {}, 0, 0
    with zipfile.ZipFile(origem) as z:
        alvos = [("xl/workbook.xml", "workbookProtection", "workbook")] + [(p, "sheetProtection", "") for p in _partes_planilhas(z)]
        for parte, tag, prefixo in alvos:
            if parte not in z.namelist():
                continue
            raiz = etree.fromstring(z.read(parte))
            mudou = False
            for el in list(raiz.iter(_q(tag))):
                if _senha_confere(el, senha or "", prefixo):
                    el.getparent().remove(el)
                    tiradas += 1
                    mudou = True
                else:
                    mantidas += 1
            if mudou:
                trocas[parte] = _xml_bytes(raiz)
    if not tiradas and mantidas:
        raise ErroProtecao("senha incorreta.")
    _reescrever_zip(origem, destino, trocas)
    return tiradas, mantidas


# ══════════════════════════════════════════════════════════════════════════════
#  Word e Excel instalados (senha para abrir; Word: bloquear a edição)
# ══════════════════════════════════════════════════════════════════════════════
_PS_COMUM = r"""
param([string]$job, [string]$saida)
$ErrorActionPreference = 'Stop'
$j = Get-Content -Raw -Encoding UTF8 $job | ConvertFrom-Json
$res = [pscustomobject]@{ ok = $false; erro = '' }
$app = $null; $meus = @()
$nomeProc = '__PROC__'
$antes = @(Get-Process $nomeProc -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
try {
  $app = New-Object -ComObject __PROGID__
  $app.Visible = $false
  $app.DisplayAlerts = __ALERTAS__
  $meus = @(Get-Process $nomeProc -ErrorAction SilentlyContinue | Where-Object { $antes -notcontains $_.Id } | ForEach-Object { $_.Id })
__CORPO__
  $res.ok = $true
} catch { $res.erro = $_.Exception.Message }
finally {
  try { __SAIR__ } catch {}
  if ($app) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {} }
  Start-Sleep -Milliseconds 500
  foreach ($id in $meus) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }   # só o que ESTE script abriu
}
ConvertTo-Json -InputObject $res | Out-File -Encoding utf8 $saida
"""

_CORPO_WORD = r"""
  $abrir = $env:CPDF_SENHA_ABRIR; $edicao = $env:CPDF_SENHA_EDICAO
  $atualAbrir = $env:CPDF_SENHA_ATUAL_ABRIR; $atualEdicao = $env:CPDF_SENHA_ATUAL_EDICAO
  $falta = [Type]::Missing
  if ($j.operacao -eq 'bloquear') {
    $d = $app.Documents.Open($j.src, $false, $true)
    try {
      if ($d.ProtectionType -ne -1) { throw 'O documento já tem restrição de edição.' }
      if ($j.marca) {
        # marca d'água: o desenho do modelo escolhido (já esmaecido) atrás do texto, no cabeçalho de cada seção, cobrindo a página
        $i = 0
        foreach ($s in $d.Sections) {
          $i++
          $img = $j.marca; $prop = [double]$j.marca_prop
          if ($s.PageSetup.PageWidth -gt $s.PageSetup.PageHeight) { $img = $j.marca_deitada; $prop = [double]$j.marca_deitada_prop }
          $larg = [double]$s.PageSetup.PageWidth
          $alt = $larg * $prop
          if ($alt -gt $s.PageSetup.PageHeight) { $alt = [double]$s.PageSetup.PageHeight; $larg = $alt / $prop }
          $tipos = @(1)
          if ($s.PageSetup.DifferentFirstPageHeaderFooter) { $tipos += 2 }
          if ($s.PageSetup.OddAndEvenPagesHeaderFooter) { $tipos += 3 }
          foreach ($k in $tipos) {
            $h = $s.Headers.Item($k)
            if ($i -gt 1 -and $h.LinkToPrevious) { continue }
            $f = $h.Shapes.AddPicture($img, $false, $true, 0, 0, $larg, $alt, $h.Range)
            $f.Name = 'MarcaDaguaEscritorio'
            $f.LockAspectRatio = $true
            $f.WrapFormat.Type = 5
            $f.RelativeHorizontalPosition = 1
            $f.RelativeVerticalPosition = 1
            $f.Left = -999995
            $f.Top = -999995
          }
        }
      }
      $modoRestricao = ($j.modo -eq 'restricao')
      $sGrav = ''; if ($edicao -and -not $modoRestricao) { $sGrav = $edicao }
      $sAbrir = ''; if ($abrir) { $sAbrir = $abrir }
      # senha para abrir e senha para modificar vão no próprio SaveAs2 (a propriedade Document.Password só aceita 15 caracteres)
      if ($sAbrir -or $sGrav) { $d.SaveAs2([ref]$j.dst, [ref]16, [ref]$false, [ref]$sAbrir, [ref]$false, [ref]$sGrav) } else { $d.SaveAs2([ref]$j.dst, [ref]16) }
      # A TRAVA VEM DEPOIS DE SALVAR: se travar antes, o Word perde a restrição ao gravar com senha para abrir
      if ($edicao -and $modoRestricao) { $d.Protect(3, $false, $edicao); $d.Save() }
    } finally { $d.Close([ref]$false) }
    if ($edicao) {
      # confere o arquivo gravado, reabrindo: só dá certo se a trava estiver mesmo lá
      $pa = 'cpdf-nenhuma'; if ($abrir) { $pa = $abrir }
      if ($modoRestricao) {
        $v = $app.Documents.Open($j.dst, $false, $true, $false, $pa)
        try { if ($v.ProtectionType -ne 3) { throw 'O Word não manteve a trava de edição no arquivo. Nada foi gravado.' } } finally { $v.Close([ref]$false) }
      }
    }
  } else {
    # SEMPRE informar alguma senha: sem ela o Word abre uma janela invisível perguntando e fica parado. Se o arquivo não tem senha, ela é ignorada.
    $pa = 'cpdf-nenhuma'; if ($atualAbrir) { $pa = $atualAbrir }
    $pg = 'cpdf-nenhuma'; if ($atualEdicao) { $pg = $atualEdicao }
    $d = $app.Documents.Open($j.src, $false, $false, $false, $pa, $falta, $false, $pg)
    try {
      if ($d.WriteReserved -and $d.ReadOnly) { throw 'Senha de edição incorreta.' }
      if ($d.ProtectionType -ne -1) {
        if ($atualEdicao) { try { $d.Unprotect($atualEdicao) } catch {} }
        if ($d.ProtectionType -ne -1) { throw 'Senha de edição incorreta.' }
      }
      # as senhas saem no próprio salvar (vazias): mexer em $d.Password / $d.WritePassword falha com senha de mais de 15 caracteres
      $d.SaveAs2([ref]$j.dst, [ref]16, [ref]$false, [ref]'', [ref]$false, [ref]'')
    } finally { $d.Close([ref]$false) }
  }
"""

_CORPO_EXCEL = r"""
  $abrir = $env:CPDF_SENHA_ABRIR; $atualAbrir = $env:CPDF_SENHA_ATUAL_ABRIR
  $falta = [Type]::Missing
  if ($j.operacao -eq 'marca') {
    # marca d'água: o logo (já esmaecido) no cabeçalho de cada planilha — aparece atrás dos dados na visualização de página e na impressão
    $wb = $app.Workbooks.Open($j.src, 0, $false)
    try {
      foreach ($ws in $wb.Worksheets) {
        $ps = $ws.PageSetup
        $img = $j.marca; $prop = [double]$j.marca_prop; $larg = 500
        if ($ps.Orientation -eq 2) { $img = $j.marca_deitada; $prop = [double]$j.marca_deitada_prop; $larg = 680 }
        $ps.CenterHeader = '&G'
        $ps.CenterHeaderPicture.Filename = $img
        $ps.CenterHeaderPicture.LockAspectRatio = -1
        $ps.CenterHeaderPicture.Width = $larg
        $ps.CenterHeaderPicture.Height = $larg * $prop
      }
      $wb.SaveAs($j.dst, 51)
    } finally { $wb.Close($false) }
  } elseif ($j.operacao -eq 'bloquear') {
    $wb = $app.Workbooks.Open($j.src, 0, $true)
    try { $wb.SaveAs($j.dst, 51, $abrir) } finally { $wb.Close($false) }
  } else {
    if ($atualAbrir) { $wb = $app.Workbooks.Open($j.src, 0, $false, $falta, $atualAbrir) } else { $wb = $app.Workbooks.Open($j.src, 0, $false) }
    try {
      $wb.Password = ''
      $wb.SaveAs($j.dst, 51)
    } finally { $wb.Close($false) }
  }
"""


def _script_office(app):
    if app == "Word":
        return (_PS_COMUM.replace("__PROC__", "WINWORD").replace("__PROGID__", "Word.Application").replace("__ALERTAS__", "0")
                .replace("__CORPO__", _CORPO_WORD).replace("__SAIR__", "$app.Quit([ref]$false)"))
    return (_PS_COMUM.replace("__PROC__", "EXCEL").replace("__PROGID__", "Excel.Application").replace("__ALERTAS__", "$false")
            .replace("__CORPO__", _CORPO_EXCEL).replace("__SAIR__", "$app.Quit()"))


def office_disponivel(tipo):
    from modulos_central.conteudo import _tem_office
    return _tem_office({"docx": "Word.Application", "xlsx": "Excel.Application"}[tipo])


def _pids(imagem):
    """PIDs dos processos com esse nome (ex.: 'EXCEL.EXE'), para saber depois quais são novos."""
    try:
        r = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {imagem}", "/FO", "CSV", "/NH"], capture_output=True, text=True, errors="replace",
                           timeout=20, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return {int(m.group(1)) for m in re.finditer(r'"[^"]+","(\d+)"', r.stdout)}
    except Exception:
        return set()


def _encerrar_novos(imagem, antes):
    """Depois de um estouro de tempo: fecha o Office INVISÍVEL (sem nenhuma janela) que ficou para trás e que não existia antes.
    Nunca toca num Word/Excel que a pessoa esteja usando (esses têm janela e já existiam)."""
    novos = sorted(_pids(imagem) - antes)
    if not novos:
        return
    lista = ",".join(str(n) for n in novos)
    script = f"Get-Process -Id {lista} -ErrorAction SilentlyContinue | Where-Object {{ $_.MainWindowHandle -eq 0 }} | Stop-Process -Force"
    try:
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script], capture_output=True, timeout=30,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception:
        pass


def _usar_office(tipo, operacao, origem, destino, abrir="", edicao="", atual_abrir="", atual_edicao="", tirar_abrir=False, tempo=None,
                 marca=None, modo_word="restricao"):
    app = "Word" if tipo == "docx" else "Excel"
    if not office_disponivel(tipo):
        raise ErroProtecao(f"para isso é preciso ter o Microsoft {app} instalado neste computador.")
    if tempo is None:                                           # 90 s + 4 s por MB do arquivo (no máximo 15 min)
        try:
            tempo = min(900, 90 + 4 * os.path.getsize(origem) / 1048576)
        except OSError:
            tempo = 180
    imagem = "WINWORD.EXE" if tipo == "docx" else "EXCEL.EXE"
    pids_antes = _pids(imagem)
    pasta = tempfile.mkdtemp(prefix="cpdf_prot_")
    try:
        ps1, job, saida = (os.path.join(pasta, n) for n in ("p.ps1", "job.json", "res.json"))
        with open(ps1, "w", encoding="utf-8-sig") as f:
            f.write(_script_office(app))
        with open(job, "w", encoding="utf-8") as f:
            json.dump({"operacao": operacao, "src": os.path.abspath(origem), "dst": os.path.abspath(destino), "tirar_abrir": bool(tirar_abrir),
                       "marca": os.path.abspath(marca["retrato"][0]) if marca else "", "marca_prop": marca["retrato"][1] if marca else 0,
                       "marca_deitada": os.path.abspath(marca["paisagem"][0]) if marca else "", "marca_deitada_prop": marca["paisagem"][1] if marca else 0,
                       "modo": modo_word}, f)
        env = dict(os.environ, CPDF_SENHA_ABRIR=abrir, CPDF_SENHA_EDICAO=edicao, CPDF_SENHA_ATUAL_ABRIR=atual_abrir,
                   CPDF_SENHA_ATUAL_EDICAO=atual_edicao)
        try:
            proc = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", ps1, job, saida],
                                  env=env, capture_output=True, timeout=tempo, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except subprocess.TimeoutExpired:
            _encerrar_novos(imagem, pids_antes)
            raise ErroProtecao(f"o {app} demorou demais e foi interrompido (talvez estivesse esperando uma resposta numa janela). "
                               "Tente de novo; se repetir, feche o programa e confira o arquivo.")
        if not os.path.isfile(saida):
            motivo = (proc.stderr or proc.stdout or b"").decode("utf-8", "replace").strip().replace("\r", " ").replace("\n", " ")
            raise ErroProtecao(f"o PowerShell não respondeu (código {proc.returncode}). {motivo[:160]}")
        r = json.loads(open(saida, encoding="utf-8-sig").read())
        if not r.get("ok") or not os.path.isfile(destino):
            msg = str(r.get("erro") or "o arquivo não foi gerado").strip()
            baixa = msg.lower()
            if ("senha" in baixa and any(p in baixa for p in ("incorret", "correta", "inválid", "invalid"))) or "password" in baixa:
                raise ErroProtecao("senha incorreta.")
            raise ErroProtecao(msg[:200])
    finally:
        shutil.rmtree(pasta, ignore_errors=True)


# ══════════════════════════════════════════════════════════════════════════════
#  Marca d'água (o logo do escritório)
# ══════════════════════════════════════════════════════════════════════════════
INTENSIDADE_PADRAO = 18          # % de "tinta" da marca d'água
FAIXAS_DA_MARCA = 7              # no modelo "grade": quantas faixas diagonais de logos em cada página
MODELOS_MARCA = {"grade": "Grade diagonal (várias faixas)", "faixa": "Uma faixa diagonal", "centro": "Grande no centro",
                 "inclinada": "Grande na diagonal", "rodape": "Pequena no rodapé", "canto": "Pequena no canto de cima"}


def _sem_moldura(img):
    """Tira a linha fina de moldura que muitos logos recortados trazem numa ou mais bordas (até 3 pontos de cada lado)."""
    from PIL import ImageStat
    for lado in ("cima", "baixo", "esquerda", "direita"):
        for _ in range(3):
            w, h = img.size
            if w < 10 or h < 10:
                break
            borda, dentro, resto = {"cima": ((0, 0, w, 1), (0, 2, w, 3), (0, 1, w, h)), "baixo": ((0, h - 1, w, h), (0, h - 3, w, h - 2), (0, 0, w, h - 1)),
                                    "esquerda": ((0, 0, 1, h), (2, 0, 3, h), (1, 0, w, h)), "direita": ((w - 1, 0, w, h), (w - 3, 0, w - 2, h), (0, 0, w - 1, h))}[lado]
            a = ImageStat.Stat(img.crop(borda).convert("L"))
            b = ImageStat.Stat(img.crop(dentro).convert("L"))
            if a.mean[0] < 235 and a.stddev[0] < 12 and b.mean[0] > 235:        # linha lisa e escura, com branco logo ao lado
                img = img.crop(resto)
            else:
                break
    return img


def _logo_no_tamanho(logo, largura, altura_max):
    """O logo com `largura` pontos (sem passar de `altura_max` de altura), em "RGBa" (cor já multiplicada: girar não deixa contorno)."""
    from PIL import Image
    lw = max(1, round(largura))
    lh = max(1, round(logo.height * lw / logo.width))
    if lh > altura_max:                                       # logo "alto" (quadrado, brasão): limita pela altura
        lh = max(1, round(altura_max))
        lw = max(1, round(logo.width * lh / logo.height))
    return logo.convert("RGBa").resize((lw, lh), Image.LANCZOS)


def _pagina_marca(logo, modelo, largura, altura):
    """Uma página transparente (largura×altura, em pontos de imagem) com o logo arrumado conforme o `modelo` (ver MODELOS_MARCA)."""
    import math
    from PIL import Image
    menor = min(largura, altura)
    diagonal = math.hypot(largura, altura)
    angulo = math.degrees(math.atan2(altura, largura))
    pagina = Image.new("RGBa", (largura, altura), (0, 0, 0, 0))

    def no_meio(img):
        pagina.paste(img, ((largura - img.width) // 2, (altura - img.height) // 2))

    if modelo == "centro":
        no_meio(_logo_no_tamanho(logo, menor * 0.62, menor * 0.40))
    elif modelo == "inclinada":
        no_meio(_logo_no_tamanho(logo, diagonal * 0.62, menor * 0.30).rotate(angulo, resample=Image.BICUBIC, expand=True))
    elif modelo in ("rodape", "canto"):
        p = _logo_no_tamanho(logo, menor * 0.27, menor * 0.11)
        margem = round(menor * 0.045)
        if modelo == "rodape":
            pagina.paste(p, ((largura - p.width) // 2, altura - margem - p.height))
        else:
            pagina.paste(p, (largura - margem - p.width, margem))
    elif modelo == "faixa":
        p = _logo_no_tamanho(logo, menor * 0.22, menor * 0.14)
        vao = round(p.width * 0.30)
        quantos = max(3, int((diagonal * 0.86 + vao) // (p.width + vao)))
        faixa = Image.new("RGBa", (quantos * p.width + (quantos - 1) * vao, p.height), (0, 0, 0, 0))
        for i in range(quantos):
            faixa.paste(p, (i * (p.width + vao), 0))
        no_meio(faixa.rotate(angulo, resample=Image.BICUBIC, expand=True))
    else:                                                     # "grade": várias faixas paralelas na diagonal
        p = _logo_no_tamanho(logo, menor * 0.20, menor * 0.12)
        entre_faixas = (2 * largura * altura / diagonal) / FAIXAS_DA_MARCA     # espaço entre uma faixa e outra, atravessando a página
        passo = round(p.width * 1.45)                         # de um logo ao próximo, na mesma faixa
        lado = int(diagonal) + 2 * passo                      # quadrado grande o bastante para girar sem sobrar canto vazio
        grade = Image.new("RGBa", (lado, lado), (0, 0, 0, 0))
        meio = FAIXAS_DA_MARCA // 2
        for f in range(-meio, meio + 1):
            y = round(lado / 2 + f * entre_faixas - p.height / 2)
            x = round(lado / 2 - p.width / 2 + (passo / 2 if f % 2 else 0))    # faixas vizinhas desencontradas
            x -= passo * (x // passo + 1)
            while x < lado:
                grade.paste(p, (x, y))
                x += passo
        grade = grade.rotate(angulo, resample=Image.BICUBIC)
        esquerda, cima = (lado - largura) // 2, (lado - altura) // 2
        pagina = grade.crop((esquerda, cima, esquerda + largura, cima + altura))
    return pagina.convert("RGBA")


def _logo_esmaecido(imagem, intensidade):
    """Abre o logo, tira a moldura, deixa o branco transparente, recorta e esmaece."""
    from PIL import Image, ImageChops
    try:
        with Image.open(imagem) as original:
            img = original.convert("RGBA")
    except Exception as e:
        raise ErroProtecao(f"não consegui abrir a imagem da marca d'água ({str(e)[:60]}).")
    img = _sem_moldura(Image.alpha_composite(Image.new("RGBA", img.size, (255, 255, 255, 255)), img).convert("RGB"))
    r, g, b = img.split()
    tinta = ImageChops.invert(ImageChops.darker(ImageChops.darker(r, g), b))       # quanto mais longe do branco, mais "tinta"
    alfa = tinta.point(lambda v: 0 if v < 14 else min(255, int(v * 1.15)))         # o branco fica transparente
    img = img.convert("RGBA")
    caixa = alfa.point(lambda v: 255 if v > 20 else 0).getbbox()
    if not caixa:
        raise ErroProtecao("a imagem da marca d'água está em branco.")
    forca = max(3, min(100, int(intensidade))) / 100
    img.putalpha(alfa.point(lambda v: int(v * forca)))
    return img.crop(caixa)


def preparar_marca(imagem, intensidade, pasta, modelo="grade"):
    """Monta a marca d'água do `modelo` para página em pé e deitada (PNG com transparência em `pasta`).
    Devolve {'retrato': (caminho, altura/largura), 'paisagem': (caminho, altura/largura)}."""
    logo = _logo_esmaecido(imagem, intensidade)
    prontas = {}
    for nome, (largura, altura) in (("retrato", (1240, 1754)), ("paisagem", (1754, 1240))):        # A4 a 150 dpi
        destino = os.path.join(pasta, f"marca_{nome}.png")
        _pagina_marca(logo, modelo, largura, altura).save(destino)
        prontas[nome] = (destino, altura / largura)
    return prontas


def previa_marca(imagem, intensidade, modelo, largura=150):
    """Miniatura (imagem PIL) de uma página de exemplo com a marca d'água, para mostrar na tela antes de bloquear."""
    from PIL import Image, ImageDraw
    w, h = 496, 702
    folha = Image.new("RGBA", (w, h), (255, 255, 255, 255))
    d = ImageDraw.Draw(folha)
    d.rectangle((60, 62, 290, 76), fill=(70, 70, 70, 255))                      # "título" e "linhas de texto"
    for i in range(22):
        y = 112 + i * 22
        d.rectangle((60, y, w - 60 - (140 if i % 6 == 5 else (i * 37) % 40), y + 6), fill=(168, 168, 168, 255))
    folha.alpha_composite(_pagina_marca(_logo_esmaecido(imagem, intensidade), modelo, w, h))
    return folha.convert("RGB").resize((largura, round(h * largura / w)), Image.LANCZOS)


def _marcar_pdf(documento, marca):
    """Põe a marca em cada página (por cima, esmaecida: assim aparece também em página digitalizada)."""
    ja = {}
    for pagina in documento:
        r = pagina.rect                                  # como a pessoa VÊ a página (já com a rotação)
        nome = "paisagem" if r.width > r.height else "retrato"
        alvo = fitz.Rect(0, 0, r.width, r.height) * pagina.derotation_matrix
        if nome in ja:
            pagina.insert_image(alvo, xref=ja[nome], rotate=pagina.rotation, overlay=True)
        else:
            ja[nome] = pagina.insert_image(alvo, filename=marca[nome][0], rotate=pagina.rotation, overlay=True)


# ══════════════════════════════════════════════════════════════════════════════
#  Entradas únicas usadas pela tela
# ══════════════════════════════════════════════════════════════════════════════
def bloquear(origem, destino, abrir="", edicao="", permitir_pdf=("imprimir",), marca=None, modo_word="restricao"):
    """Grava em `destino` uma cópia bloqueada de `origem`. abrir/edicao: senhas ('' = não usa esse bloqueio).
    Para PDF, `permitir_pdf` diz o que continua liberado quando há bloqueio de edição.
    marca: (imagem do logo, intensidade em %, modelo de MODELOS_MARCA) para marca d'água, ou None (sem o modelo: grade).
    modo_word: 'restricao' (documento travado, "Restringir Edição": a trava acompanha as cópias salvas) ou 'gravacao' (o Word pede a
    senha para modificar ao abrir; quem abrir como somente leitura consegue salvar uma cópia e editar)."""
    tipo = tipo_do_arquivo(origem)
    if tipo is None:
        raise ErroProtecao("tipo de arquivo não suportado (use PDF, Word .docx ou Excel .xlsx).")
    if not abrir and not edicao and not marca:
        raise ErroProtecao("escolha o que fazer: senha para abrir, bloqueio da edição ou marca d'água.")
    if eh_legado(origem):                        # .doc/.xls: o Office converte para .docx/.xlsx e o resto segue normal
        nova = LEGADOS[os.path.splitext(origem)[1].lower()]
        if os.path.splitext(destino)[1].lower() != nova:
            raise ErroProtecao(f"o resultado de um arquivo antigo precisa terminar em {nova}.")
        tmp = tempfile.mkdtemp(prefix="cpdf_prot_")
        try:
            meio = os.path.join(tmp, "meio" + nova)
            _usar_office(tipo, "desbloquear", origem, meio, tirar_abrir=False)          # só converte (sem senhas)
            return bloquear(meio, destino, abrir, edicao, permitir_pdf, marca, modo_word)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    est = estado(origem)
    if est["abrir"]:
        raise ErroProtecao("o arquivo já pede senha para abrir: use “Desbloquear” primeiro.")
    if tipo == "docx" and edicao and len(edicao) > LIMITE_SENHA_EDICAO_WORD:
        raise ErroProtecao(f"no Word a senha de edição pode ter no máximo {LIMITE_SENHA_EDICAO_WORD} caracteres: o Word ignora o que passar disso "
                           "(quem souber só esses primeiros caracteres consegue liberar). Use uma senha mais curta.")
    tmp = tempfile.mkdtemp(prefix="cpdf_prot_")
    try:
        pronta = preparar_marca(marca[0], marca[1], tmp, *marca[2:3]) if marca else None
        if tipo == "pdf":
            fonte = origem
            if pronta:
                fonte = os.path.join(tmp, "marcado.pdf") if (abrir or edicao) else destino
                with fitz.open(origem) as d:
                    if d.needs_pass:
                        raise ErroProtecao("este PDF já tem senha: use “Desbloquear” primeiro.")
                    _marcar_pdf(d, pronta)
                    d.save(fonte, garbage=1, deflate=True)
            if abrir or edicao:
                bloquear_pdf(fonte, destino, abrir, edicao, permitir_pdf if edicao else None)
        elif tipo == "docx":
            _usar_office("docx", "bloquear", origem, destino, abrir=abrir, edicao=edicao, marca=pronta, modo_word=modo_word)
        else:
            atual = origem
            if pronta:                                        # 1º a marca d'água (Excel)
                saida = os.path.join(tmp, "marcado.xlsx") if (abrir or edicao) else destino
                _usar_office("xlsx", "marca", atual, saida, marca=pronta)
                atual = saida
            if edicao:                                        # depois a proteção das planilhas (sem Excel)
                saida = os.path.join(tmp, "protegido.xlsx") if abrir else destino
                bloquear_xlsx_edicao(atual, saida, edicao)
                atual = saida
            if abrir:                                         # por último a senha para abrir (Excel)
                _usar_office("xlsx", "bloquear", atual, destino, abrir=abrir)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def desbloquear(origem, destino, senha_abrir="", senha_edicao=""):
    """Grava em `destino` uma cópia sem os bloqueios que as senhas informadas conseguem tirar. Devolve um texto com o que foi feito."""
    tipo = tipo_do_arquivo(origem)
    if tipo is None:
        raise ErroProtecao("tipo de arquivo não suportado (use PDF, Word .docx ou Excel .xlsx).")
    if eh_legado(origem):                        # .doc/.xls: abre com as senhas, tira o que der e grava no formato novo
        nova = LEGADOS[os.path.splitext(origem)[1].lower()]
        if os.path.splitext(destino)[1].lower() != nova:
            raise ErroProtecao(f"o resultado de um arquivo antigo precisa terminar em {nova}.")
        tmp = tempfile.mkdtemp(prefix="cpdf_prot_")
        try:
            meio = os.path.join(tmp, "meio" + nova)
            _usar_office(tipo, "desbloquear", origem, meio, atual_abrir=senha_abrir, atual_edicao=senha_edicao, tirar_abrir=True)
            if tipo == "xlsx" and _protecoes_xlsx(meio):
                desbloquear_xlsx_edicao(meio, destino, senha_edicao or senha_abrir)
            else:
                shutil.copy2(meio, destino)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        return "arquivo antigo convertido para " + nova + " e liberado"
    est = estado(origem)
    if not est["abrir"] and not est["edicao"]:
        raise ErroProtecao("este arquivo não tem bloqueio.")
    if tipo == "pdf":
        desbloquear_pdf(origem, destino, senha_abrir, senha_edicao)
        return "bloqueio do PDF retirado"
    if tipo == "docx":
        if "modificar" in est["detalhe"] and not senha_edicao:
            raise ErroProtecao("informe a senha para modificar (no campo da senha de edição).")
        try:
            _usar_office("docx", "desbloquear", origem, destino, atual_abrir=senha_abrir, atual_edicao=senha_edicao, tirar_abrir=est["abrir"])
        except ErroProtecao as e:
            if "comando falhou" in str(e).lower():              # é assim que o Word recusa a senha para modificar
                raise ErroProtecao("senha incorreta.")
            raise
        return "bloqueio do Word retirado"
    atual = origem
    tmp = tempfile.mkdtemp(prefix="cpdf_prot_")
    try:
        if est["abrir"]:                                      # 1º a senha para abrir (Excel), depois as proteções (direto no arquivo)
            meio = os.path.join(tmp, "meio.xlsx")
            _usar_office("xlsx", "desbloquear", atual, meio, atual_abrir=senha_abrir)
            atual = meio
        msg = "senha para abrir retirada" if est["abrir"] else ""
        if _protecoes_xlsx(atual):
            tiradas, mantidas = desbloquear_xlsx_edicao(atual, destino, senha_edicao or senha_abrir)
            msg = (msg + "; " if msg else "") + f"{tiradas} proteção(ões) retirada(s)" + (f" ({mantidas} continuam, com outra senha)" if mantidas else "")
        else:
            shutil.copy2(atual, destino)
        return msg
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
