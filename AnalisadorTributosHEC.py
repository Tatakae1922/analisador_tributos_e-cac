"""
====================================================================
 ANALISADOR DE TRIBUTOS RECOLHIDOS (DARF / DAS)  —  Programa Unico
 HEC ASSESSORIA CONTABIL S/S LTDA.
====================================================================

Le PDFs de "Comprovante de Arrecadacao" (DARF e DAS, inclusive
Simples Nacional) — inclusive relatorios com varios comprovantes no
mesmo arquivo (um por pagina) — e extrai, para cada codigo de tributo
listado em "Composicao do Documento de Arrecadacao": o codigo, a
descricao, o valor principal, a multa, os juros, o total calculado
(Principal+Multa+Juros) e confere automaticamente se bate com o total
que o proprio documento informa. Tambem traz a competencia (ou
periodo de apuracao), a data de vencimento, o numero do documento e a
data de arrecadacao (paga).

INSTALACAO (se for rodar o .py direto, sem o executavel)
----------------------------------------------------------
    pip install pdfplumber pandas openpyxl customtkinter pillow
====================================================================
"""

import os
import sys
import threading
from datetime import datetime
from pathlib import Path

import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

from motor_tributos import analisar_pdf, COLUNAS_EXCEL

try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = False

try:
    from PIL import Image
    PIL_OK = True
except ImportError:
    PIL_OK = False


def _caminho_recurso(nome_arquivo: str) -> str:
    """Resolve o caminho de um arquivo (ex.: logo.png) tanto rodando o
    .py direto quanto empacotado pelo PyInstaller (onedir/onefile)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, nome_arquivo)


# ====================================================================
# IDENTIDADE VISUAL — mesma paleta usada no Conciliador HEC e no
# Analisador de Retencoes (extraida da logo: globo verde-azulado)
# ====================================================================
VERDE_HEC       = "#00926E"
VERDE_ESCURO    = "#00674E"
VERDE_CLARO     = "#E3F3EE"
CINZA_HEC       = "#9A9A9C"
CINZA_ESCURO    = "#5A5A5C"
COR_FUNDO       = "#101214"
COR_FUNDO_MENU  = "#181B1E"
COR_CARD        = "#1C1F22"
COR_CARD_ATIVO  = "#153029"
COR_BORDA       = "#2B2F33"
COR_TEXTO       = "#FFFFFF"
COR_MUTED       = "#9AA0A6"
COR_ERRO        = "#C00000"
COR_ALERTA      = "#E08A00"

FONTE = "Calibri"
NOME_ESCRITORIO = "HEC ASSESSORIA CONTABIL S/S LTDA."

COLUNAS_TABELA = [
    ("arquivo", "Arquivo", 150),
    ("pagina", "Pag.", 45),
    ("tipo_documento", "Tipo", 55),
    ("competencia", "Competencia / Periodo", 130),
    ("numero_documento", "No Documento", 150),
    ("codigo", "Codigo", 60),
    ("descricao", "Descricao", 260),
    ("valor_principal", "Principal", 95),
    ("valor_multa", "Multa", 95),
    ("valor_juros", "Juros", 95),
    ("valor_total_calculado", "Total Calculado", 105),
    ("valor_total_documento", "Total no Documento", 110),
    ("confere", "Confere?", 80),
    ("data_arrecadacao", "Data Arrecadacao", 105),
]


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("green")

        self.title("Analisador de Tributos Recolhidos (DARF/DAS) — HEC Assessoria Contabil")
        self.geometry("1360x820")
        self.minsize(1100, 640)
        self.configure(fg_color=COR_FUNDO)

        self._arquivos: list[Path] = []
        self._resultados: list[dict] = []
        self._logo_img = None

        self._build_menu()
        self._build_area_principal()

    # ---------------------------------------------------------------
    def _build_menu(self):
        m = ctk.CTkFrame(self, width=225, corner_radius=0, fg_color=COR_FUNDO_MENU)
        m.pack(side="left", fill="y")
        m.pack_propagate(False)

        if PIL_OK:
            try:
                im = Image.open(_caminho_recurso("logo.png"))
                ctk.CTkLabel(m, image=ctk.CTkImage(im, im, size=(120, 120)),
                             text="").pack(pady=(28, 10))
                self._logo_img = im
            except Exception:
                ctk.CTkLabel(m, text="HEC", font=ctk.CTkFont(FONTE, 40, "bold"),
                             text_color=VERDE_HEC).pack(pady=(40, 10))
        else:
            ctk.CTkLabel(m, text="HEC", font=ctk.CTkFont(FONTE, 40, "bold"),
                         text_color=VERDE_HEC).pack(pady=(40, 10))

        ctk.CTkLabel(m, text="ANALISADOR DE", font=ctk.CTkFont(FONTE, 16, "bold"),
                     text_color=COR_TEXTO).pack()
        ctk.CTkLabel(m, text="TRIBUTOS RECOLHIDOS", font=ctk.CTkFont(FONTE, 15, "bold"),
                     text_color=VERDE_HEC, wraplength=190, justify="center").pack(pady=(0, 4))
        ctk.CTkLabel(m, text="DARF · DAS\nSimples Nacional",
                     font=ctk.CTkFont(FONTE, 11), text_color=COR_MUTED,
                     justify="center").pack(pady=(0, 20))

        self._lbl_resumo_menu = ctk.CTkLabel(
            m, text="Nenhum arquivo\nanexado ainda.", font=ctk.CTkFont(FONTE, 11),
            text_color=COR_MUTED, justify="left")
        self._lbl_resumo_menu.pack(padx=18, anchor="w")

        ctk.CTkLabel(m, text=NOME_ESCRITORIO, font=ctk.CTkFont(FONTE, 9),
                     text_color=CINZA_HEC, wraplength=190,
                     justify="center").pack(side="bottom", pady=16)

    # ---------------------------------------------------------------
    def _build_area_principal(self):
        area = ctk.CTkFrame(self, fg_color=COR_FUNDO)
        area.pack(side="left", fill="both", expand=True, padx=22, pady=20)

        # --- card de anexos -------------------------------------------------
        card1 = ctk.CTkFrame(area, fg_color=COR_CARD, border_color=COR_BORDA,
                              border_width=1, corner_radius=10)
        card1.pack(fill="x", pady=(0, 14))
        ctk.CTkLabel(card1, text="1.  Anexe os PDFs de Comprovante de Arrecadacao",
                     font=ctk.CTkFont(FONTE, 14, "bold"),
                     text_color=COR_TEXTO).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(card1, text="Pode anexar comprovantes avulsos (DARF/DAS) ou relatorios com "
                                  "varios comprovantes no mesmo PDF (um por pagina).",
                     font=ctk.CTkFont(FONTE, 11), text_color=COR_MUTED,
                     justify="left").pack(anchor="w", padx=16, pady=(0, 10))

        fbtns = ctk.CTkFrame(card1, fg_color="transparent")
        fbtns.pack(fill="x", padx=16, pady=(0, 12))
        ctk.CTkButton(fbtns, text="+ Adicionar arquivos", height=36,
                      fg_color=VERDE_HEC, hover_color=VERDE_ESCURO,
                      font=ctk.CTkFont(FONTE, 12, "bold"),
                      command=self._adicionar_arquivos).pack(side="left", padx=(0, 8))
        ctk.CTkButton(fbtns, text="+ Adicionar pasta", height=36,
                      fg_color="transparent", border_width=1, border_color=VERDE_HEC,
                      text_color=VERDE_HEC, hover_color=COR_CARD_ATIVO,
                      font=ctk.CTkFont(FONTE, 12, "bold"),
                      command=self._adicionar_pasta).pack(side="left", padx=(0, 8))
        ctk.CTkButton(fbtns, text="Remover selecionados", height=36,
                      fg_color="transparent", border_width=1, border_color=CINZA_HEC,
                      text_color=CINZA_HEC, hover_color=COR_CARD_ATIVO,
                      font=ctk.CTkFont(FONTE, 12),
                      command=self._remover_selecionados).pack(side="left", padx=(0, 8))
        ctk.CTkButton(fbtns, text="Limpar tudo", height=36,
                      fg_color="transparent", border_width=1, border_color=COR_ERRO,
                      text_color=COR_ERRO, hover_color=COR_CARD_ATIVO,
                      font=ctk.CTkFont(FONTE, 12),
                      command=self._limpar_tudo).pack(side="left")

        self._estilo_treeview()
        frm_lista = ctk.CTkFrame(card1, fg_color=COR_FUNDO, corner_radius=6)
        frm_lista.pack(fill="x", padx=16, pady=(0, 16))
        self._lista = ttk.Treeview(frm_lista, columns=("arquivo",), show="headings",
                                    height=4, style="HEC.Treeview")
        self._lista.heading("arquivo", text="Arquivos anexados")
        self._lista.column("arquivo", anchor="w")
        self._lista.pack(fill="x", padx=2, pady=2)

        # --- card de execucao -------------------------------------------------
        card2 = ctk.CTkFrame(area, fg_color=COR_CARD, border_color=COR_BORDA,
                              border_width=1, corner_radius=10)
        card2.pack(fill="x", pady=(0, 14))
        ctk.CTkLabel(card2, text="2.  Execute a analise",
                     font=ctk.CTkFont(FONTE, 14, "bold"),
                     text_color=COR_TEXTO).pack(anchor="w", padx=16, pady=(14, 8))

        exe = ctk.CTkFrame(card2, fg_color="transparent")
        exe.pack(fill="x", padx=16, pady=(0, 14))
        self._btn_analisar = ctk.CTkButton(
            exe, text="ANALISAR COMPROVANTES", height=46, width=260,
            fg_color=VERDE_HEC, hover_color=VERDE_ESCURO,
            font=ctk.CTkFont(FONTE, 13, "bold"), command=self._iniciar_analise)
        self._btn_analisar.pack(side="left")
        self._progresso = ctk.CTkProgressBar(exe, progress_color=VERDE_HEC)
        self._progresso.pack(side="left", fill="x", expand=True, padx=16)
        self._progresso.set(0)
        self._lbl_status = ctk.CTkLabel(card2, text="Pronto para iniciar.",
                                         font=ctk.CTkFont(FONTE, 11),
                                         text_color=COR_MUTED)
        self._lbl_status.pack(anchor="w", padx=16, pady=(0, 14))

        # --- card de resultados -------------------------------------------------
        card3 = ctk.CTkFrame(area, fg_color=COR_CARD, border_color=COR_BORDA,
                              border_width=1, corner_radius=10)
        card3.pack(fill="both", expand=True)

        topo = ctk.CTkFrame(card3, fg_color="transparent")
        topo.pack(fill="x", padx=16, pady=(14, 6))
        ctk.CTkLabel(topo, text="3.  Tributos extraidos, com conferencia automatica",
                     font=ctk.CTkFont(FONTE, 14, "bold"),
                     text_color=COR_TEXTO).pack(side="left")
        ctk.CTkButton(topo, text="Exportar Excel", height=34, width=150,
                      fg_color=VERDE_HEC, hover_color=VERDE_ESCURO,
                      font=ctk.CTkFont(FONTE, 12, "bold"),
                      command=self._exportar).pack(side="right")
        ctk.CTkButton(topo, text="Abrir pasta", height=34, width=110,
                      fg_color="transparent", border_width=1, border_color=CINZA_HEC,
                      text_color=CINZA_HEC, hover_color=COR_CARD_ATIVO,
                      font=ctk.CTkFont(FONTE, 12),
                      command=self._abrir_pasta_exportacao).pack(side="right", padx=(0, 8))

        self._lbl_sumario = ctk.CTkLabel(card3, text="", font=ctk.CTkFont(FONTE, 11),
                                          text_color=COR_MUTED, anchor="w")
        self._lbl_sumario.pack(fill="x", padx=16, pady=(0, 8))

        frm_tree = ctk.CTkFrame(card3, fg_color=COR_FUNDO, corner_radius=6)
        frm_tree.pack(fill="both", expand=True, padx=16, pady=(0, 16))

        cols = [c for c, _, _ in COLUNAS_TABELA]
        hdrs = [h for _, h, _ in COLUNAS_TABELA]
        larg = [w for _, _, w in COLUNAS_TABELA]

        sbv = ttk.Scrollbar(frm_tree, orient="vertical")
        sbh = ttk.Scrollbar(frm_tree, orient="horizontal")
        sbv.pack(side="right", fill="y")
        sbh.pack(side="bottom", fill="x")

        self._tree = ttk.Treeview(frm_tree, columns=cols, show="headings",
                                   yscrollcommand=sbv.set, xscrollcommand=sbh.set,
                                   style="HEC.Treeview")
        self._tree.pack(fill="both", expand=True)
        sbv.config(command=self._tree.yview)
        sbh.config(command=self._tree.xview)
        for c, h, w in zip(cols, hdrs, larg):
            self._tree.heading(c, text=h)
            self._tree.column(c, width=w, minwidth=45, anchor="w")

        self._tree.tag_configure("divergente", foreground=COR_ERRO)
        self._tree.tag_configure("erro", foreground=COR_ALERTA)

        self._pasta_exportacao = None
        self._last_export_path = None

    # ---------------------------------------------------------------
    def _estilo_treeview(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("HEC.Treeview", background=COR_FUNDO, fieldbackground=COR_FUNDO,
                         foreground=COR_TEXTO, font=(FONTE, 9), rowheight=24, borderwidth=0)
        style.configure("HEC.Treeview.Heading", background=COR_FUNDO_MENU,
                         foreground=VERDE_HEC, font=(FONTE, 9, "bold"), relief="flat")
        style.map("HEC.Treeview", background=[("selected", COR_CARD_ATIVO)],
                   foreground=[("selected", COR_TEXTO)])
        style.map("HEC.Treeview.Heading", background=[("active", COR_FUNDO_MENU)])

    # ---------------------------------------------------------------
    def _adicionar_arquivos(self):
        caminhos = filedialog.askopenfilenames(title="Selecionar PDFs de Comprovante de Arrecadacao",
                                                filetypes=[("PDF", "*.pdf *.PDF"), ("Todos", "*.*")])
        self._registrar_novos(Path(c) for c in caminhos)

    def _adicionar_pasta(self):
        pasta = filedialog.askdirectory(title="Selecionar pasta com PDFs")
        if not pasta:
            return
        self._registrar_novos(sorted(Path(pasta).glob("*.[pP][dD][fF]")))

    def _registrar_novos(self, candidatos):
        existentes = {str(p) for p in self._arquivos}
        novos = 0
        for p in candidatos:
            if str(p) not in existentes:
                self._arquivos.append(p)
                self._lista.insert("", "end", values=(p.name,))
                existentes.add(str(p))
                novos += 1
        self._atualizar_resumo_menu()
        if novos:
            self._lbl_status.configure(text=f"{novos} arquivo(s) adicionado(s). Total: {len(self._arquivos)}.")

    def _remover_selecionados(self):
        for item in self._lista.selection():
            idx = self._lista.index(item)
            self._lista.delete(item)
            del self._arquivos[idx]
        self._atualizar_resumo_menu()

    def _limpar_tudo(self):
        self._arquivos.clear()
        for item in self._lista.get_children():
            self._lista.delete(item)
        self._tree.delete(*self._tree.get_children())
        self._resultados.clear()
        self._lbl_sumario.configure(text="")
        self._atualizar_resumo_menu()
        self._lbl_status.configure(text="Lista limpa.")

    def _atualizar_resumo_menu(self):
        self._lbl_resumo_menu.configure(text=f"{len(self._arquivos)} arquivo(s)\nanexado(s).")

    # ---------------------------------------------------------------
    def _iniciar_analise(self):
        if not self._arquivos:
            messagebox.showwarning("Sem arquivos", "Anexe pelo menos um PDF antes de analisar.")
            return
        self._btn_analisar.configure(state="disabled", text="Analisando...")
        self._tree.delete(*self._tree.get_children())
        self._resultados.clear()
        self._progresso.set(0)
        threading.Thread(target=self._rodar_analise, daemon=True).start()

    def _rodar_analise(self):
        total = len(self._arquivos)
        for i, arq in enumerate(self._arquivos, 1):
            self.after(0, lambda a=arq, idx=i: self._lbl_status.configure(
                text=f"Analisando {idx}/{total}: {a.name}"))
            try:
                linhas = analisar_pdf(arq)
            except Exception as e:
                linhas = [{"arquivo": arq.name, "pagina": 0, "erro": str(e),
                           "tipo_documento": "", "cnpj": "", "razao_social": "",
                           "competencia": "", "data_vencimento": "", "numero_documento": "",
                           "codigo": "", "descricao": "", "valor_principal": "", "valor_multa": "",
                           "valor_juros": "", "valor_total_calculado": "", "valor_total_documento": "",
                           "confere": "", "data_arrecadacao": ""}]
            self._resultados.extend(linhas)
            self.after(0, lambda idx=i: self._progresso.set(idx / total))
        self.after(0, self._finalizar_analise)

    def _finalizar_analise(self):
        for r in self._resultados:
            self._adicionar_linha(r)

        total_linhas = len(self._resultados)
        com_erro = sum(1 for r in self._resultados if r.get("erro"))
        divergentes = sum(1 for r in self._resultados if r.get("confere") == "DIVERGENTE")
        ok = total_linhas - com_erro - divergentes

        resumo = (f"{total_linhas} linha(s) de tributo em {len(self._arquivos)} arquivo(s)   ·   "
                  f"{ok} conferida(s) OK   ·   {divergentes} divergente(s)")
        if com_erro:
            resumo += f"   ·   {com_erro} pagina(s) com erro/aviso"
        self._lbl_sumario.configure(text=resumo)

        if divergentes:
            messagebox.showwarning(
                "Divergencias encontradas",
                f"{divergentes} linha(s) onde Principal + Multa + Juros nao bate com o "
                f"total informado no documento. Confira as linhas em vermelho na tabela.")

        self._btn_analisar.configure(state="normal", text="ANALISAR COMPROVANTES")
        self._lbl_status.configure(
            text=f"Analise concluida. {ok} OK, {divergentes} divergente(s), {com_erro} com erro.")

    def _adicionar_linha(self, r):
        def v(c):
            return r.get(c) or ""
        vals = tuple(v(c) for c, _, _ in COLUNAS_TABELA)
        tag = ""
        if r.get("erro"):
            tag = "erro"
        elif r.get("confere") == "DIVERGENTE":
            tag = "divergente"
        self._tree.insert("", "end", values=vals, tags=(tag,) if tag else ())

    # ---------------------------------------------------------------
    def _exportar(self):
        if not self._resultados:
            messagebox.showwarning("Sem dados", "Execute a analise primeiro.")
            return
        if not HAS_PANDAS:
            messagebox.showerror("Dependencia", "Instale: pip install pandas openpyxl")
            return

        sugerido = f"tributos_recolhidos_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        caminho = filedialog.asksaveasfilename(title="Salvar Excel", defaultextension=".xlsx",
                                                initialfile=sugerido, filetypes=[("Excel", "*.xlsx")])
        if not caminho:
            return

        linhas = []
        for r in self._resultados:
            linha = {}
            for campo, label in COLUNAS_EXCEL:
                v = r.get(campo, "")
                linha[label] = v if v is not None else ""
            linhas.append(linha)
        df = pd.DataFrame(linhas)
        try:
            df.to_excel(caminho, index=False)
            self._last_export_path = caminho
            self._lbl_status.configure(text=f"Exportado: {Path(caminho).name}")
            messagebox.showinfo("Exportado!", f"Arquivo salvo em:\n{caminho}\n\n{len(linhas)} linha(s).")
        except PermissionError:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            novo = Path(caminho).with_stem(Path(caminho).stem + f"_{ts}")
            df.to_excel(str(novo), index=False)
            self._last_export_path = str(novo)
            self._lbl_status.configure(text=f"Exportado como: {novo.name}")
            messagebox.showinfo("Exportado!", f"Arquivo estava aberto. Salvo como:\n{novo}")

    def _abrir_pasta_exportacao(self):
        if not self._last_export_path:
            messagebox.showinfo("Nada exportado ainda", "Exporte o Excel primeiro.")
            return
        os.startfile(str(Path(self._last_export_path).parent))


if __name__ == "__main__":
    app = App()
    app.mainloop()
