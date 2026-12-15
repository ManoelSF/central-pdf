# -*- coding: utf-8 -*-
"""
drop_nativo.py — ARRASTAR E SOLTAR arquivos do Explorer para janelas Tk, SEM instalar nada (usa o próprio Windows).

É o plano B de quem não consegue instalar o tkinterdnd2 (ex.: rede com proxy). Funciona assim: todas as partes da
janela passam a aceitar arquivos (WS_EX_ACCEPTFILES) e a mensagem WM_DROPFILES do Windows é lida por um "gancho"
na janela.

    import drop_nativo
    if drop_nativo.disponivel():
        drop_nativo.habilitar(janela_tk, lambda caminhos: ...)   # recebe a lista de caminhos soltos
"""
import os

try:
    import ctypes
    from ctypes import wintypes
except Exception:                       # pragma: no cover
    ctypes = None

WM_DROPFILES = 0x0233
WM_COPYGLOBALDATA = 0x0049
GWLP_WNDPROC = -4
GWL_EXSTYLE = -20
WS_EX_ACCEPTFILES = 0x00000010
MSGFLT_ALLOW = 1


def disponivel() -> bool:
    return bool(os.name == "nt" and ctypes is not None)


if disponivel():
    _LRESULT = ctypes.c_ssize_t
    _WNDPROC = ctypes.WINFUNCTYPE(_LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
    _user32, _shell32 = ctypes.windll.user32, ctypes.windll.shell32
    _user32.SetWindowLongPtrW.restype = ctypes.c_void_p
    _user32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
    _user32.GetWindowLongPtrW.restype = ctypes.c_void_p
    _user32.GetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int]
    _user32.CallWindowProcW.restype = _LRESULT
    _user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    _user32.DefWindowProcW.restype = _LRESULT
    _user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    _shell32.DragQueryFileW.restype = wintypes.UINT
    _shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
    _shell32.DragFinish.argtypes = [ctypes.c_void_p]
    _shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]


def _ler_hdrop(hdrop):
    n = _shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
    caminhos = []
    for i in range(n):
        tam = _shell32.DragQueryFileW(hdrop, i, None, 0)
        buf = ctypes.create_unicode_buffer(tam + 1)
        _shell32.DragQueryFileW(hdrop, i, buf, tam + 1)
        caminhos.append(buf.value)
    return caminhos


class _Gancho:
    def __init__(self, raiz, callback):
        self.raiz, self.callback = raiz, callback
        self.velhos = {}                           # hwnd → procedimento original da janela
        self._proc = _WNDPROC(self._wndproc)       # precisa ficar guardado (senão o Python o apaga e o programa fecha)
        self._ativo = True
        self._varrer()

    def _wndproc(self, hwnd, msg, wparam, lparam):
        if msg == WM_DROPFILES:
            try:
                caminhos = _ler_hdrop(wparam)
            except Exception:
                caminhos = []
            finally:
                try:
                    _shell32.DragFinish(wparam)
                except Exception:
                    pass
            if caminhos:
                try:
                    self.raiz.after(10, lambda c=caminhos: self.callback(c))
                except Exception:
                    pass
            return 0
        velho = self.velhos.get(hwnd)
        if velho:
            return _user32.CallWindowProcW(velho, hwnd, msg, wparam, lparam)
        return _user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    def _aplicar(self, widget):
        try:
            hwnd = widget.winfo_id()
        except Exception:
            return
        if not hwnd or hwnd in self.velhos:
            return
        try:
            estilo = _user32.GetWindowLongPtrW(hwnd, GWL_EXSTYLE) or 0
            _user32.SetWindowLongPtrW(hwnd, GWL_EXSTYLE, estilo | WS_EX_ACCEPTFILES)
            _shell32.DragAcceptFiles(hwnd, True)
            try:                                   # deixa passar mesmo que o programa rode "como administrador"
                _user32.ChangeWindowMessageFilterEx(hwnd, WM_DROPFILES, MSGFLT_ALLOW, None)
                _user32.ChangeWindowMessageFilterEx(hwnd, WM_COPYGLOBALDATA, MSGFLT_ALLOW, None)
            except Exception:
                pass
            velho = _user32.SetWindowLongPtrW(hwnd, GWLP_WNDPROC, ctypes.cast(self._proc, ctypes.c_void_p))
            self.velhos[hwnd] = velho
        except Exception:
            pass

    def _varrer(self, w=None):
        """Aplica em toda a janela (e repete de tempos em tempos, porque telas novas aparecem durante o uso)."""
        if not self._ativo:
            return
        try:
            if w is None:
                topo = self.raiz
                try:
                    pai = _user32.GetAncestor(topo.winfo_id(), 2)           # GA_ROOT: a moldura da janela
                    if pai and pai not in self.velhos:
                        self._aplicar_hwnd(pai)
                except Exception:
                    pass
                w = topo
            self._aplicar(w)
            for filho in w.winfo_children():
                self._varrer(filho)
            if w is self.raiz:
                self.raiz.after(1500, self._varrer)
        except Exception:
            pass

    def _aplicar_hwnd(self, hwnd):
        class _F:
            def __init__(s, h):
                s.h = h

            def winfo_id(s):
                return s.h
        self._aplicar(_F(hwnd))


def habilitar(raiz, callback):
    """Liga o arrastar-e-soltar de arquivos na janela `raiz`. `callback(lista_de_caminhos)` roda na thread da tela."""
    if not disponivel():
        return None
    return _Gancho(raiz, callback)
