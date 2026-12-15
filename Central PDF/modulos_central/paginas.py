# -*- coding: utf-8 -*-
"""Ferramentas de PÁGINAS: Juntar (em sequência) e Intercalar (frente e verso)."""
import os
import re
import tkinter as tk
from tkinter import ttk, filedialog
import fitz
from modulos_central.nucleo import AbaBase, resolver_lista
from modulos_central import pdf_extras as X


# ──────────────────────────────────────────────────────────────────────────────
#  ABA 2: JUNTAR PDFS
# ──────────────────────────────────────────────────────────────────────────────
def _chave_natural(nome):
    """Ordem natural: 'doc2' vem antes de 'doc10' (e não depois de 'doc1')."""
    return [(0, int(t), "") if t.isdigit() else (1, 0, t) for t in re.split(r"(\d+)", nome.lower()) if t != ""]


class AbaJuntar(AbaBase):
    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        
        self.var_pasta = tk.StringVar(value=config.get("pasta", ""))
        self.var_saida_nome = tk.StringVar(value=config.get("saida_nome", "Unificado.pdf"))
        self.var_indice = tk.BooleanVar(value=config.get("indice", False))
        self.var_marcadores = tk.BooleanVar(value=config.get("marcadores", False))
        self.var_fls = tk.BooleanVar(value=config.get("numerar_fls", False))
        
        self._criar_layout()
        
    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Configurações de Unificação ")
        frm.pack(fill="x", **self.pad)
        
        ttk.Label(frm, text="Pasta com os PDFs:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_pasta, width=60).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm, text="...", width=3, command=lambda: self.var_pasta.set(filedialog.askdirectory())).grid(row=0, column=2, **self.pad)
        self._botao_arquivos(frm, self.var_pasta, 0, 3)
        
        ttk.Label(frm, text="Nome do Arquivo Unificado:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_saida_nome, width=30).grid(row=1, column=1, sticky="w", **self.pad)
        frm.columnconfigure(1, weight=1)

        extra = ttk.LabelFrame(self._conteudo, text=" Para processos e petições (opcional) ")
        extra.pack(fill="x", **self.pad)
        ttk.Checkbutton(extra, text="Índice clicável no início (um item por arquivo, com “fls. N”)", variable=self.var_indice).grid(
            row=0, column=0, sticky="w", **self.pad)
        ttk.Checkbutton(extra, text="Marcadores no painel lateral do leitor (um por arquivo)", variable=self.var_marcadores).grid(
            row=1, column=0, sticky="w", **self.pad)
        ttk.Checkbutton(extra, text="Numerar as folhas (fls. 1/21, em todas as páginas; o índice conta como fls. 1)", variable=self.var_fls).grid(
            row=2, column=0, sticky="w", **self.pad)
        ttk.Label(extra, text="Os títulos vêm do nome de cada arquivo, sem o número de ordem:  “03 - Contrato social.pdf”  →  Contrato social.",
                  style="Suave.TLabel").grid(row=3, column=0, sticky="w", padx=10, pady=(0, 6))

        self.btn_executar = ttk.Button(self._conteudo, text="Mesclar Documentos", command=self._iniciar_thread)
        self.btn_executar.pack(pady=10)
        
        self._criar_area_log(height=15, expand=True)

    def obter_config(self) -> dict:
        return {
            "pasta": self._persistente(self.var_pasta),
            "saida_nome": self.var_saida_nome.get(),
            "indice": self.var_indice.get(), "marcadores": self.var_marcadores.get(), "numerar_fls": self.var_fls.get()
        }



    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            pasta, lista = resolver_lista(self.var_pasta.get())
            nome_res = self.var_saida_nome.get().strip()
            
            if not os.path.isdir(pasta):
                self._log("❌ Diretório informado inválido.")
                return
                
            if lista is not None:
                arquivos = sorted((os.path.basename(p) for p in lista), key=_chave_natural)
            else:
                arquivos = [f for f in os.listdir(pasta) if f.lower().endswith('.pdf')]
                arquivos.sort(key=_chave_natural)

            if not arquivos:
                self._log("⚠️ Nenhum arquivo .pdf localizado na pasta.")
                return

            self._log("⏳ Unificando arquivos na ordem natural (1, 2, ... 10, 11):")
            if self.var_indice.get() or self.var_marcadores.get() or self.var_fls.get():
                for arq in arquivos:
                    self._log(f"  -> Adicionando: {arq}")
                caminho_saida = os.path.join(pasta, nome_res)
                info = X.juntar_com_indice([os.path.join(pasta, a) for a in arquivos], caminho_saida,
                                           indice=self.var_indice.get(), marcadores=self.var_marcadores.get(),
                                           numerar=self.var_fls.get(), log=self._log)
                self._log(f"  ({info['paginas']} páginas" + (f", {info['paginas_indice']} de índice" if info['paginas_indice'] else "") + ")")
            else:
                merger = fitz.open()
                for arq in arquivos:
                    self._log(f"  -> Adicionando: {arq}")
                    doc_temp = fitz.open(os.path.join(pasta, arq))
                    merger.insert_pdf(doc_temp)
                    doc_temp.close()

                caminho_saida = os.path.join(pasta, nome_res)
                merger.save(caminho_saida)
                merger.close()
            
            self._log(f"\n✨ Sucesso! Documento final unificado em:\n{caminho_saida}")
        except Exception as e:
            self._log(f"❌ Ocorreu um erro: {e}")
        finally:
            self.btn_executar.config(state="normal")





# ──────────────────────────────────────────────────────────────────────────────
#  ABA 9: INTERCALAR PDFS
# ──────────────────────────────────────────────────────────────────────────────
class AbaIntercalarPDFs(AbaBase):
    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
 
        self.var_pasta_origem = tk.StringVar(value=config.get("pasta_origem_intercalar", ""))
        self.var_qtd = tk.IntVar(value=config.get("qtd_arquivos", 2))
        self.var_dest = tk.StringVar(value=config.get("dest_intercalar", ""))
        self.var_nome_saida = tk.StringVar(value=config.get("nome_saida_intercalar", "Intercalado.pdf"))
 
        self._criar_layout()
 
    def _criar_layout(self):
        frm_entrada = ttk.LabelFrame(self._conteudo, text=" Entrada ")
        frm_entrada.pack(fill="x", **self.pad)
 
        ttk.Label(frm_entrada, text="Pasta com os PDFs:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_entrada, textvariable=self.var_pasta_origem, width=50).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm_entrada, text="...", width=3, command=lambda: self.var_pasta_origem.set(filedialog.askdirectory())).grid(row=0, column=2, **self.pad)
        self._botao_arquivos(frm_entrada, self.var_pasta_origem, 0, 3)
 
        ttk.Label(frm_entrada, text="Quantidade de Arquivos Esperada:").grid(row=1, column=0, sticky="w", **self.pad)
        sb_qtd9 = ttk.Spinbox(frm_entrada, from_=2, to=50, textvariable=self.var_qtd, width=5)
        sb_qtd9.grid(row=1, column=1, sticky="w", **self.pad)
        self._tooltip(sb_qtd9, "Os PDFs da pasta são lidos em ordem alfabética pelo nome (ex.: a.pdf, b.pdf, c.pdf...).")
        frm_entrada.columnconfigure(1, weight=1)
 
        frm_saida = ttk.LabelFrame(self._conteudo, text=" Saída ")
        frm_saida.pack(fill="x", **self.pad)
        ttk.Label(frm_saida, text="Pasta Destino:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_saida, textvariable=self.var_dest, width=45).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm_saida, text="...", width=3, command=lambda: self.var_dest.set(filedialog.askdirectory())).grid(row=0, column=2, **self.pad)
        ttk.Label(frm_saida, text="Nome do Arquivo Final:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(frm_saida, textvariable=self.var_nome_saida, width=45).grid(row=1, column=1, sticky="ew", **self.pad)
        frm_saida.columnconfigure(1, weight=1)
 
        self.btn_executar = ttk.Button(self._conteudo, text="Intercalar", command=self._iniciar_thread)
        self.btn_executar.pack(pady=10)
 
        self._criar_area_log(height=12, expand=True)
 
    def obter_config(self) -> dict:
        return {
            "pasta_origem_intercalar": self._persistente(self.var_pasta_origem),
            "qtd_arquivos": int(self.var_qtd.get()),
            "dest_intercalar": self.var_dest.get(),
            "nome_saida_intercalar": self.var_nome_saida.get(),
        }
 
 
 
    def _caminho_unico(self, caminho):
        base, ext = os.path.splitext(caminho)
        candidato = caminho
        contador = 2
        while os.path.exists(candidato):
            candidato = f"{base} ({contador}){ext}"
            contador += 1
        return candidato
 
    def _processar(self):
        p_orig, _lista = resolver_lista(self.var_pasta_origem.get())
        p_dest = self.var_dest.get().strip()
        qtd_esperada = int(self.var_qtd.get())
        nome_saida = self.var_nome_saida.get().strip() or "Intercalado.pdf"
        if not nome_saida.lower().endswith(".pdf"):
            nome_saida += ".pdf"
 
        if not os.path.isdir(p_orig):
            self._log("❌ Selecione uma pasta de entrada válida.")
            return
        if not os.path.isdir(p_dest):
            self._log("❌ Selecione uma pasta de destino válida.")
            return
 
        caminhos = sorted(
            (_lista if _lista is not None else
             (os.path.join(p_orig, f) for f in os.listdir(p_orig) if f.lower().endswith(".pdf"))),
            key=lambda c: _chave_natural(os.path.basename(c)),
        )
        if _lista is not None:
            qtd_esperada = len(caminhos)      # arquivos escolhidos à mão: a quantidade é a escolhida
 
        if not caminhos:
            self._log("❌ Nenhum PDF encontrado na pasta de entrada.")
            return
 
        if len(caminhos) != qtd_esperada:
            nomes = ", ".join(os.path.basename(c) for c in caminhos)
            self._log(
                f"❌ Esperado {qtd_esperada} arquivo(s), mas a pasta tem {len(caminhos)}: {nomes}. "
                "Ajuste a quantidade ou a pasta e tente de novo."
            )
            return
 
        self._log("📂 Arquivos encontrados (ordem alfabética):")
        for i, c in enumerate(caminhos):
            self._log(f"  {i + 1}. {os.path.basename(c)}")
 
        self.btn_executar.config(state="disabled")
        docs = []
        try:
            docs = [fitz.open(c) for c in caminhos]
            paginas = [len(d) for d in docs]
 
            if len(set(paginas)) > 1:
                detalhes = ", ".join(f"{os.path.basename(caminhos[i])}: {p} pág." for i, p in enumerate(paginas))
                self._log(f"❌ Os arquivos têm números de páginas diferentes ({detalhes}). Operação cancelada.")
                return
 
            total_paginas = paginas[0]
            self._log(f"📄 {len(docs)} arquivos com {total_paginas} páginas cada. Intercalando...")
 
            doc_saida = fitz.open()
            for idx_pag in range(total_paginas):
                for idx_arquivo, doc in enumerate(docs):
                    doc_saida.insert_pdf(doc, from_page=idx_pag, to_page=idx_pag)
                    self._log(f"  Pág {doc_saida.page_count}: {os.path.basename(caminhos[idx_arquivo])}, página original {idx_pag + 1}")
 
            out_path = self._caminho_unico(os.path.join(p_dest, nome_saida))
            doc_saida.save(out_path)
            total_final = doc_saida.page_count
            doc_saida.close()
 
            self._log(f"\n✨ Arquivo intercalado gerado: {os.path.basename(out_path)} ({total_final} páginas).")
        except Exception as e:
            self._log(f"❌ Erro operacional: {e}")
        finally:
            for d in docs:
                d.close()
            self.btn_executar.config(state="normal")
