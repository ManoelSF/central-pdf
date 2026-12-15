# pyright: reportArgumentType=false, reportAttributeAccessIssue=false, reportCallIssue=false, reportOptionalMemberAccess=false, reportIndexIssue=false
# (avisos só do editor: o tkinter é dinâmico e o "**self.pad" nos .pack/.grid não é erro de verdade)
# >>> módulos compartilhados: pasta "_comum" (ao lado das pastas dos programas) >>>
import os as _os, sys as _sys
_COMUM = _os.path.normpath(_os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "..", "_comum"))
if _os.path.isdir(_COMUM) and _COMUM not in _sys.path:
    _sys.path.append(_COMUM)
_os.chdir(_os.path.dirname(_os.path.abspath(__file__)))   # config/log relativos ficam ao lado do programa
# <<< pasta _comum <<<
"""Central PDF — ponto de entrada. O programa é dividido em módulos (pasta modulos_central/):
  nucleo     Núcleo: importações comuns, localização do Tesseract, funções de apoio, Tooltip, AbaBase e AbaGrupo.
  paginas    Juntar (em sequência) e Intercalar (frente e verso).
  protocolo  Preparar p/ protocolo: numerar folhas, reduzir/dividir por MB, OCR, endireitar, páginas por folha.
  conteudo   Imagens/Word/Excel em PDF e Tarjar dados sensíveis.
  exportar   PDF em outros formatos (imagens, texto, Word, Excel).
  renomear   Renomear (pelo conteúdo, corrigir, sufixos), buscar nome, listar nomes e códigos.
  destinos   Enviar para as pastas (mapa de pastas e envio); a lógica fica em mapa_pastas.py.
  receitas   Automatizar em lote.
  busca_intencao  Busca por descrição (offline).
  app        Janela principal (CentralPDFApp), menu lateral e ajustes de arrastar-e-soltar.
Na raiz: mesa_visual.py (Editar PDF), ocultar_dados.py, cadastro_ui.py, mapa_pastas.py, tema_central.py (visuais), cpdf_*.py.
"""
from modulos_central.app import CentralPDFApp, main      # CentralPDFApp também é usado pelos testes


if __name__ == "__main__":
    main()
