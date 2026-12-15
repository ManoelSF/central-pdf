# -*- coding: utf-8 -*-
"""
desfazer.py — "Desfazer" genérico para programas que criam, copiam, movem,
renomeiam, sobrescrevem ou apagam arquivos.

Uso básico:

    from desfazer import Diario

    diario = Diario("Nome do programa")
    with diario.registrar():
        ...  # qualquer código que mexa em arquivos
    ...
    if diario.tem_o_que_desfazer():
        resumo = diario.desfazer()          # devolve texto com o resultado

Enquanto `registrar()` está ativo, as funções de arquivo mais comuns
(open p/ escrita, os.rename/replace/remove, shutil.move/copy*, os.makedirs,
fitz.Document.save) são observadas. Antes de qualquer arquivo ser
sobrescrito ou apagado, uma cópia de segurança é guardada numa pasta
temporária; `desfazer()` aplica tudo ao contrário.

Limitações (informadas no resumo do desfazer):
  • shutil.rmtree e escritas feitas fora do Python (programas externos)
    não são revertidas.
  • Os backups ficam em %TEMP%; vale só enquanto o programa está aberto
    (um registro novo substitui o anterior).
"""

import builtins
import io
import os
import shutil
import tempfile
import threading
import time
import uuid
from contextlib import contextmanager

_orig = {
    "open": builtins.open,
    "io_open": io.open,
    "rename": os.rename,
    "replace": os.replace,
    "remove": os.remove,
    "unlink": os.unlink,
    "makedirs": os.makedirs,
    "mkdir": os.mkdir,
    "rmdir": os.rmdir,
    "move": shutil.move,
    "copy": shutil.copy,
    "copy2": shutil.copy2,
    "copyfile": shutil.copyfile,
    "rmtree": shutil.rmtree,
}

_PASTA_BACKUP = os.path.join(tempfile.gettempdir(), "desfazer_backups")
_lock = threading.RLock()
_ativo = None                # diário ativo (só um por vez)
_local = threading.local()   # evita registrar chamadas internas das funções patchadas


def _abs(p):
    try:
        return os.path.abspath(os.fspath(p))
    except Exception:
        return None


def _modo_escrita(modo: str) -> bool:
    return any(c in modo for c in "wax+")


class Diario:
    def __init__(self, nome="programa", ignorar=()):
        self.nome = nome
        self.ops = []                 # operações na ordem em que ocorreram
        self.seguros = set()          # caminhos cujo conteúdo original já está garantido
        self.irreversiveis = 0
        self._ignorar = {_abs(p) for p in ignorar if p}
        self._pasta = None

    # ── ciclo de vida ────────────────────────────────────────────────────────
    def tem_o_que_desfazer(self) -> bool:
        return bool(self.ops)

    def _limpar_backups(self):
        if self._pasta and os.path.isdir(self._pasta):
            _orig["rmtree"](self._pasta, ignore_errors=True)
        self._pasta = None

    def _nova_pasta(self):
        if not self._pasta:
            os.makedirs(_PASTA_BACKUP, exist_ok=True)
            self._pasta = tempfile.mkdtemp(prefix="reg_", dir=_PASTA_BACKUP)
        return self._pasta

    @contextmanager
    def registrar(self):
        """Observa as operações de arquivo feitas dentro do bloco `with`.
        Cada novo registro substitui o anterior."""
        global _ativo
        with _lock:
            if _ativo is not None:        # já há um registro em andamento: apenas passa
                yield self
                return
            self._limpar_backups()
            self.ops = []
            self.seguros = set()
            self.irreversiveis = 0
            _ativo = self
            _instalar()
        try:
            yield self
        finally:
            with _lock:
                _desinstalar()
                _ativo = None

    # ── gravação das operações ───────────────────────────────────────────────
    def _ignorado(self, caminho):
        if caminho is None:
            return True
        if caminho in self._ignorar:
            return True
        base = os.path.normcase(caminho)
        for pref in (os.path.normcase(tempfile.gettempdir()),
                     os.path.normcase(_PASTA_BACKUP)):
            if base.startswith(pref + os.sep) or base == pref:
                return True
        return "__pycache__" in base

    def _guardar(self, caminho) -> str:
        """Copia o arquivo existente para a pasta de backup e devolve o caminho da cópia."""
        destino = os.path.join(self._nova_pasta(), uuid.uuid4().hex)
        with _Guarda():
            _orig["copy2"](caminho, destino)
        return destino

    def garantir(self, caminho):
        """Chamado ANTES de algo escrever em `caminho`."""
        caminho = _abs(caminho)
        if self._ignorado(caminho) or caminho in self.seguros:
            return
        with _lock:
            if caminho in self.seguros:
                return
            if os.path.isfile(caminho):
                try:
                    self.ops.append(("backup", caminho, self._guardar(caminho)))
                except Exception:
                    self.irreversiveis += 1
            elif not os.path.exists(caminho):
                self.ops.append(("criado", caminho))
            self.seguros.add(caminho)

    def _antes_de_substituir(self, dst):
        """Destino de rename/move que já existe: guarda o conteúdo anterior."""
        dst = _abs(dst)
        if self._ignorado(dst):
            return
        if os.path.isfile(dst) and dst not in self.seguros:
            try:
                self.ops.append(("backup", dst, self._guardar(dst)))
            except Exception:
                self.irreversiveis += 1

    def renomeado(self, src, dst):
        src, dst = _abs(src), _abs(dst)
        if self._ignorado(src) and self._ignorado(dst):
            return
        self.ops.append(("renomeado", src, dst))
        if src in self.seguros:         # arquivo criado nesta execução continua "novo"
            self.seguros.add(dst)
        self.seguros.discard(src)

    def removido(self, caminho):
        """Chamado ANTES da remoção: move o arquivo para o backup (mesmo disco = instantâneo)."""
        caminho = _abs(caminho)
        if self._ignorado(caminho) or not os.path.isfile(caminho):
            return False
        try:
            copia = self._guardar(caminho)
        except Exception:
            self.irreversiveis += 1
            return False
        self.ops.append(("removido", caminho, copia))
        self.seguros.discard(caminho)
        return True

    # ── desfazer ─────────────────────────────────────────────────────────────
    def desfazer(self) -> str:
        if not self.ops:
            return "Nada para desfazer."
        ok = falhas = 0
        erros = []
        with _lock, _Guarda():
            for op in reversed(self.ops):
                try:
                    tipo = op[0]
                    if tipo == "criado":
                        if os.path.isfile(op[1]):
                            _orig["remove"](op[1])
                    elif tipo == "backup":
                        os.makedirs(os.path.dirname(op[1]), exist_ok=True)
                        _orig["copy2"](op[2], op[1])
                    elif tipo == "removido":
                        os.makedirs(os.path.dirname(op[1]), exist_ok=True)
                        _orig["copy2"](op[2], op[1])
                    elif tipo == "renomeado":
                        src, dst = op[1], op[2]
                        if os.path.exists(dst) and not os.path.exists(src):
                            os.makedirs(os.path.dirname(src), exist_ok=True)
                            _orig["move"](dst, src)
                        elif not os.path.exists(dst):
                            raise FileNotFoundError(f"não encontrado: {dst}")
                        else:
                            raise FileExistsError(f"já existe no destino original: {src}")
                    elif tipo == "pasta_removida":
                        os.makedirs(op[1], exist_ok=True)
                    elif tipo == "pasta":
                        try:
                            os.rmdir(op[1])
                        except OSError:
                            pass        # pasta não vazia: mantém
                    ok += 1
                except Exception as e:
                    falhas += 1
                    erros.append(f"{os.path.basename(str(op[1]))}: {e}")
            self._limpar_backups()
            self.ops = []
            self.seguros = set()
        linhas = [f"{ok} operação(ões) desfeita(s)."]
        if falhas:
            linhas.append(f"{falhas} falha(s):")
            linhas += [f"  - {e}" for e in erros[:10]]
        if self.irreversiveis:
            linhas.append(f"{self.irreversiveis} operação(ões) não puderam ser guardadas para desfazer.")
        return "\n".join(linhas)

    def resumo(self) -> str:
        c = sum(1 for o in self.ops if o[0] == "criado")
        r = sum(1 for o in self.ops if o[0] == "renomeado")
        b = sum(1 for o in self.ops if o[0] in ("backup", "removido"))
        return f"{c} criado(s) · {r} renomeado(s)/movido(s) · {b} sobrescrito(s)/apagado(s)"


# ──────────────────────────────────────────────────────────────────────────────
#  Funções observadas (instaladas só enquanto um registro está ativo)
# ──────────────────────────────────────────────────────────────────────────────
def _interno():
    return getattr(_local, "n", 0) > 0


class _Guarda:
    def __enter__(self):
        _local.n = getattr(_local, "n", 0) + 1

    def __exit__(self, *a):
        _local.n -= 1


def _p_open(file, mode="r", *a, **k):
    d = _ativo
    if d is not None and not _interno() and isinstance(mode, str) and _modo_escrita(mode) \
            and isinstance(file, (str, bytes, os.PathLike)):
        d.garantir(file)
    return _orig["open"](file, mode, *a, **k)


def _p_io_open(file, mode="r", *a, **k):
    d = _ativo
    if d is not None and not _interno() and isinstance(mode, str) and _modo_escrita(mode) \
            and isinstance(file, (str, bytes, os.PathLike)):
        d.garantir(file)
    return _orig["io_open"](file, mode, *a, **k)


def _p_rename_like(nome):
    def f(src, dst, *a, **k):
        d = _ativo
        if d is None or _interno():
            return _orig[nome](src, dst, *a, **k)
        d._antes_de_substituir(dst)
        r = _orig[nome](src, dst, *a, **k)
        d.renomeado(src, dst)
        return r
    return f


def _p_remove_like(nome):
    def f(path, *a, **k):
        d = _ativo
        if d is None or _interno():
            return _orig[nome](path, *a, **k)
        d.removido(path)
        return _orig[nome](path, *a, **k)
    return f


def _p_move(src, dst, *a, **k):
    d = _ativo
    if d is None or _interno():
        return _orig["move"](src, dst, *a, **k)
    s = _abs(src)
    alvo = _abs(dst)
    if alvo and os.path.isdir(alvo):
        alvo = os.path.join(alvo, os.path.basename(s.rstrip("\\/")))
    if s and os.path.isdir(s):                 # mover pasta inteira: registra como renomeado
        d._antes_de_substituir(alvo)
        with _Guarda():
            r = _orig["move"](src, dst, *a, **k)
        d.ops.append(("renomeado", s, _abs(alvo)))
        return r
    d._antes_de_substituir(alvo)
    with _Guarda():
        r = _orig["move"](src, dst, *a, **k)
    d.renomeado(s, alvo)
    return r


def _p_copy_like(nome):
    def f(src, dst, *a, **k):
        d = _ativo
        if d is None or _interno():
            return _orig[nome](src, dst, *a, **k)
        alvo = _abs(dst)
        if alvo and os.path.isdir(alvo):
            alvo = os.path.join(alvo, os.path.basename(_abs(src)))
        d.garantir(alvo)
        with _Guarda():
            return _orig[nome](src, dst, *a, **k)
    return f


def _p_makedirs(name, mode=0o777, exist_ok=False):
    d = _ativo
    if d is None or _interno():
        return _orig["makedirs"](name, mode, exist_ok)
    novos = []
    p = _abs(name)
    while p and not os.path.exists(p):
        novos.append(p)
        pai = os.path.dirname(p)
        if pai == p:
            break
        p = pai
    with _Guarda():
        r = _orig["makedirs"](name, mode, exist_ok)
    for n in reversed(novos):          # mais profunda no fim → desfeita primeiro
        if not d._ignorado(n):
            d.ops.append(("pasta", n))
    return r


def _p_mkdir(path, *a, **k):
    d = _ativo
    existia = os.path.exists(path) if d is not None else True
    r = _orig["mkdir"](path, *a, **k)
    if d is not None and not _interno() and not existia and not d._ignorado(_abs(path)):
        d.ops.append(("pasta", _abs(path)))
    return r


def _p_rmdir(path, *a, **k):
    d = _ativo
    r = _orig["rmdir"](path, *a, **k)
    if d is not None and not _interno() and not d._ignorado(_abs(path)):
        d.ops.append(("pasta_removida", _abs(path)))
    return r


def _p_rmtree(path, *a, **k):
    d = _ativo
    if d is not None and not _interno():
        d.irreversiveis += 1
    return _orig["rmtree"](path, *a, **k)


_pdf_originais = {}


def _instalar():
    builtins.open = _p_open
    io.open = _p_io_open
    os.rename = _p_rename_like("rename")
    os.replace = _p_rename_like("replace")
    os.remove = _p_remove_like("remove")
    os.unlink = _p_remove_like("unlink")
    os.makedirs = _p_makedirs
    os.mkdir = _p_mkdir
    os.rmdir = _p_rmdir
    shutil.move = _p_move
    shutil.copy = _p_copy_like("copy")
    shutil.copy2 = _p_copy_like("copy2")
    shutil.copyfile = _p_copy_like("copyfile")
    shutil.rmtree = _p_rmtree
    # PyMuPDF grava em C; observa Document.save / ez_save
    try:
        import pymupdf
        Doc = pymupdf.Document
        for nome in ("save", "ez_save"):
            f = getattr(Doc, nome, None)
            if f is not None and nome not in _pdf_originais:
                _pdf_originais[nome] = f

                def _mk(orig):
                    def _save(self, filename, *a, **k):
                        d = _ativo
                        if d is not None and not _interno() and isinstance(filename, (str, os.PathLike)):
                            # salvar sobre o próprio arquivo aberto é "incremental/replace": guarda o original
                            d.garantir(filename)
                        with _Guarda():
                            return orig(self, filename, *a, **k)
                    return _save
                setattr(Doc, nome, _mk(f))
    except Exception:
        pass


def _desinstalar():
    builtins.open = _orig["open"]
    io.open = _orig["io_open"]
    os.rename = _orig["rename"]
    os.replace = _orig["replace"]
    os.remove = _orig["remove"]
    os.unlink = _orig["unlink"]
    os.makedirs = _orig["makedirs"]
    os.mkdir = _orig["mkdir"]
    os.rmdir = _orig["rmdir"]
    shutil.move = _orig["move"]
    shutil.copy = _orig["copy"]
    shutil.copy2 = _orig["copy2"]
    shutil.copyfile = _orig["copyfile"]
    shutil.rmtree = _orig["rmtree"]
    try:
        import pymupdf
        for nome, f in list(_pdf_originais.items()):
            setattr(pymupdf.Document, nome, f)
        _pdf_originais.clear()
    except Exception:
        pass


# ──────────────────────────────────────────────────────────────────────────────
#  Atalho para programas de console
# ──────────────────────────────────────────────────────────────────────────────
def executar_com_desfazer(func, nome="programa", *args, ignorar=(), **kwargs):
    """Roda `func` registrando as mudanças em arquivos e, ao final, oferece
    desfazer tudo digitando D (Enter mantém o resultado)."""
    d = Diario(nome, ignorar=ignorar)
    try:
        with d.registrar():
            func(*args, **kwargs)
    except SystemExit:
        pass
    if not d.tem_o_que_desfazer():
        return
    print("\n" + "─" * 60)
    print(f"↩  Foi possível registrar: {d.resumo()}")
    try:
        resp = input("   Digite D para DESFAZER tudo, ou Enter para manter: ").strip().lower()
    except (EOFError, KeyboardInterrupt):
        return
    if resp in ("d", "desfazer"):
        print(d.desfazer())
