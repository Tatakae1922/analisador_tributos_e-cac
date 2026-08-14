"""
====================================================================
 DESIGN BASE HEC -- v09.0 (extraido do Conciliador HEC)
 Reaproveitavel em qualquer programa novo da HEC
====================================================================
Paleta de cores, tema claro/escuro (com troca AO VIVO, sem reiniciar),
logo em alta resolucao (menu lateral + icone da janela/barra de
tarefas) e a estrutura da janela principal (menu lateral fixo + area
de conteudo rolavel com cards). Baseado em customtkinter.

COMO USAR NUM PROGRAMA NOVO
----------------------------
  1. Copie este arquivo pra pasta do programa novo.
  2. Copie tambem logo.png e logo_hec.ico (os mesmos do Conciliador
     HEC -- ja estao em alta resolucao, com fundo transparente).
  3. Troque NOME_PROGRAMA e a classe App (NOME_PROGRAMA_MENU,
     SUBTITULO_MENU, e o conteudo de _build_area_principal).
  4. No .spec ou no comando do PyInstaller, inclua os DOIS arquivos:
       --icon logo_hec.ico --add-data "logo.png;." --add-data "logo_hec.ico;."
     (--icon so pinta o .exe no Explorer; sem o --add-data do .ico o
     programa RODANDO nao acha o arquivo pra colocar na barra de
     tarefas -- os dois sao necessarios, nao um ou outro.)

  pip install customtkinter pillow
====================================================================
"""

import os
import sys

import customtkinter as ctk

try:
    from PIL import Image
    PIL_OK = True
except ImportError:
    PIL_OK = False


def _caminho_recurso(nome_arquivo: str) -> str:
    """Resolve o caminho de um arquivo (ex.: logo.png, logo_hec.ico)
    tanto rodando o .py direto quanto empacotado pelo PyInstaller
    (onedir/onefile)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, nome_arquivo)


# ====================================================================
# IDENTIDADE VISUAL -- mesma paleta usada em todos os programas HEC
# (extraida da logo: globo verde-azulado). As cores de MARCA (verde/
# cinza) sao fixas nos dois temas -- so fundo/texto/borda mudam entre
# claro/escuro.
# ====================================================================
VERDE_HEC = "#00926E"
VERDE_ESCURO = "#00674E"
VERDE_CLARO = "#E3F3EE"
CINZA_HEC = "#9A9A9C"
CINZA_ESCURO = "#5A5A5C"
COR_ERRO = "#C00000"
COR_ALERTA = "#E08A00"

_PALETA_ESCURA = {
    "COR_FUNDO": "#101214",
    "COR_FUNDO_MENU": "#181B1E",
    "COR_CARD": "#1C1F22",
    "COR_CARD_ATIVO": "#153029",
    "COR_BORDA": "#2B2F33",
    "COR_TEXTO": "#FFFFFF",
    "COR_MUTED": "#9AA0A6",
}
_PALETA_CLARA = {
    "COR_FUNDO": "#F4F5F6",
    "COR_FUNDO_MENU": "#E9EBED",
    "COR_CARD": "#FFFFFF",
    "COR_CARD_ATIVO": VERDE_CLARO,
    "COR_BORDA": "#D3D7DA",
    "COR_TEXTO": "#181A1B",
    "COR_MUTED": "#54585C",
}

FONTE = "Calibri"
NOME_ESCRITORIO = "HEC ASSESSORIA CONTABIL S/S LTDA."
VERSAO_PROGRAMA = "v01.0"  # atualize a cada nova versao gerada


def _caminho_preferencia_tema():
    """Fica ao lado do .exe (ou do .py) -- sobrevive a atualizacoes de
    versao porque nao fica dentro da pasta que o PyInstaller recria."""
    base = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "tema_preferido.txt")


def carregar_tema_preferido():
    try:
        with open(_caminho_preferencia_tema(), "r", encoding="utf-8-sig") as arquivo:
            return "claro" if arquivo.read().strip().lower() == "claro" else "escuro"
    except Exception:
        return "escuro"


def salvar_tema_preferido(tema):
    try:
        with open(_caminho_preferencia_tema(), "w", encoding="utf-8") as arquivo:
            arquivo.write(tema)
    except Exception:
        pass


TEMA_ATUAL = carregar_tema_preferido()
_paleta = _PALETA_CLARA if TEMA_ATUAL == "claro" else _PALETA_ESCURA

COR_FUNDO = _paleta["COR_FUNDO"]
COR_FUNDO_MENU = _paleta["COR_FUNDO_MENU"]
COR_CARD = _paleta["COR_CARD"]
COR_CARD_ATIVO = _paleta["COR_CARD_ATIVO"]
COR_BORDA = _paleta["COR_BORDA"]
COR_TEXTO = _paleta["COR_TEXTO"]
COR_MUTED = _paleta["COR_MUTED"]


def localizar_logo():
    """Acha o logo.png (aceita variacoes de nome), tanto rodando o .py
    direto quanto empacotado pelo PyInstaller."""
    pasta = os.path.dirname(os.path.abspath(__file__))
    if hasattr(sys, "_MEIPASS"):
        pasta = sys._MEIPASS
    for nome in ("logo", "logo_hec", "hec", "marca", "logo_escritorio"):
        for ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp"):
            c = os.path.join(pasta, nome + ext)
            if os.path.isfile(c):
                return c
    return None


class App(ctk.CTk):
    """Janela principal: menu lateral fixo (225px) com logo/titulo/tema,
    + area de conteudo rolavel a direita, organizada em "cards".

    Troque estes 2 atributos de classe pra adaptar ao programa novo:
    """
    NOME_PROGRAMA_MENU = ("NOME DO", "PROGRAMA")  # 2 linhas, ex.: ("CONCILIADOR", "HEC")
    SUBTITULO_MENU = "Descricao curta\ndo programa"

    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("Light" if TEMA_ATUAL == "claro" else "Dark")
        ctk.set_default_color_theme("green")

        self.title(f"{' '.join(self.NOME_PROGRAMA_MENU)} {VERSAO_PROGRAMA} — HEC Assessoria Contabil")
        self.geometry("1200x800")
        self.minsize(980, 620)
        self.configure(fg_color=COR_FUNDO)

        # Icone da JANELA (barra de tarefas) -- diferente do --icon do
        # PyInstaller, que so pinta o arquivo .exe no Explorer. Sem
        # este .iconbitmap aqui, a janela aberta usa o icone padrao do
        # Tk (a folha de bordo) mesmo com o .exe correto. Precisa que
        # logo_hec.ico esteja DENTRO do pacote (--add-data, nao so
        # --icon) -- confira o comando do PyInstaller no topo do
        # arquivo.
        try:
            self.iconbitmap(_caminho_recurso("logo_hec.ico"))
        except Exception:
            pass

        self.logo = localizar_logo()

        self._build_menu()
        self._build_area_principal()

    # ---------------------------------------------------------------
    def _build_menu(self):
        m = ctk.CTkFrame(self, width=225, corner_radius=0, fg_color=COR_FUNDO_MENU)
        m.pack(side="left", fill="y")
        m.pack_propagate(False)

        if PIL_OK and self.logo:
            try:
                im = Image.open(self.logo)
                ctk.CTkLabel(m, image=ctk.CTkImage(im, im, size=(120, 120)),
                             text="").pack(pady=(28, 10))
            except Exception:
                ctk.CTkLabel(m, text="HEC", font=ctk.CTkFont(FONTE, 42, "bold"),
                             text_color=VERDE_HEC).pack(pady=(40, 10))
        else:
            ctk.CTkLabel(m, text="HEC", font=ctk.CTkFont(FONTE, 42, "bold"),
                         text_color=VERDE_HEC).pack(pady=(40, 10))

        linha1, linha2 = self.NOME_PROGRAMA_MENU
        ctk.CTkLabel(m, text=linha1, font=ctk.CTkFont(FONTE, 18, "bold"),
                     text_color=COR_TEXTO).pack()
        ctk.CTkLabel(m, text=linha2, font=ctk.CTkFont(FONTE, 17, "bold"),
                     text_color=VERDE_HEC, wraplength=190, justify="center").pack(pady=(0, 4))
        ctk.CTkLabel(m, text=self.SUBTITULO_MENU,
                     font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
                     justify="center").pack(pady=(0, 20))

        ctk.CTkLabel(m, text=VERSAO_PROGRAMA, font=ctk.CTkFont(FONTE, 11),
                     text_color=CINZA_HEC).pack(side="bottom", pady=(0, 4))
        ctk.CTkLabel(m, text=NOME_ESCRITORIO, font=ctk.CTkFont(FONTE, 11),
                     text_color=CINZA_HEC, wraplength=190,
                     justify="center").pack(side="bottom", pady=(16, 4))

        # Chave Claro/Escuro -- troca AO VIVO, sem reiniciar (ver _alternar_tema)
        self._var_tema_claro = ctk.BooleanVar(value=(TEMA_ATUAL == "claro"))
        ctk.CTkSwitch(
            m, text="Modo Claro", variable=self._var_tema_claro,
            onvalue=True, offvalue=False, command=self._alternar_tema,
            progress_color=VERDE_HEC, button_color="#FFFFFF", button_hover_color="#E8E8E8",
            text_color=COR_MUTED, font=ctk.CTkFont(FONTE, 11),
        ).pack(side="bottom", pady=(0, 10))

    def _alternar_tema(self):
        novo_tema = "claro" if self._var_tema_claro.get() else "escuro"
        salvar_tema_preferido(novo_tema)
        self._aplicar_tema_ao_vivo(novo_tema)

    def _aplicar_tema_ao_vivo(self, novo_tema):
        """Troca o tema SEM reiniciar o processo: reconstroi a tela do
        zero com as cores novas. Funciona porque todos os widgets leem
        as constantes COR_* como nomes GLOBAIS do modulo a cada
        execucao -- rebinding essas constantes + reconstruir a tela e
        suficiente, sem precisar re-colorir widget por widget.

        IMPORTANTE: guarde aqui (num dict "estado_salvo", como no
        exemplo abaixo) qualquer coisa que o usuario ja tinha
        selecionado/preenchido antes da troca de tema, e restaure
        depois de reconstruir -- senao a troca de tema "limpa" a tela.
        """
        estado_salvo = {
            # ex.: "arquivos_selecionados": list(self._arquivos_selecionados),
        }

        globals()["TEMA_ATUAL"] = novo_tema
        nova_paleta = _PALETA_CLARA if novo_tema == "claro" else _PALETA_ESCURA
        for nome_constante, valor in nova_paleta.items():
            globals()[nome_constante] = valor
        ctk.set_appearance_mode("Light" if novo_tema == "claro" else "Dark")

        for widget in self.winfo_children():
            widget.destroy()
        self.configure(fg_color=COR_FUNDO)
        self._build_menu()
        self._build_area_principal()

        # restaure aqui o que foi guardado em estado_salvo

    # ---------------------------------------------------------------
    def _build_area_principal(self):
        # CTkScrollableFrame -- permite rolar quando a janela nao esta
        # maximizada e o conteudo nao cabe inteiro na tela.
        area = ctk.CTkScrollableFrame(self, fg_color=COR_FUNDO)
        area.pack(side="left", fill="both", expand=True, padx=22, pady=20)

        self._card_exemplo(area)

    def _card_exemplo(self, area):
        """Padrao de 'card': CTkFrame com borda 1px, cantos arredondados,
        um titulo em negrito, uma explicacao em texto muted, e um botao
        de acao principal (verde HEC) + um botao secundario (contorno)."""
        card = ctk.CTkFrame(area, fg_color=COR_CARD, border_color=COR_BORDA,
                             border_width=1, corner_radius=10)
        card.pack(fill="x", pady=(0, 14))

        ctk.CTkLabel(card, text="1.  Titulo do passo/secao",
                     font=ctk.CTkFont(FONTE, 16, "bold"),
                     text_color=COR_TEXTO).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(card, text="Texto explicativo curto, em cor 'muted' (discreta).",
                     font=ctk.CTkFont(FONTE, 13), text_color=COR_MUTED,
                     justify="left", wraplength=760).pack(anchor="w", padx=16, pady=(0, 10))

        linha_botoes = ctk.CTkFrame(card, fg_color="transparent")
        linha_botoes.pack(fill="x", padx=16, pady=(0, 16))

        # botao de acao PRINCIPAL -- verde HEC
        ctk.CTkButton(linha_botoes, text="Acao principal", height=34,
                      fg_color=VERDE_HEC, hover_color=VERDE_ESCURO,
                      font=ctk.CTkFont(FONTE, 13, "bold"),
                      command=lambda: None).pack(side="left", padx=(0, 8))

        # botao SECUNDARIO -- contorno, sem preenchimento
        ctk.CTkButton(linha_botoes, text="Acao secundaria", height=34,
                      fg_color="transparent", border_width=1, border_color=CINZA_HEC,
                      text_color=CINZA_HEC, hover_color=COR_CARD_ATIVO,
                      font=ctk.CTkFont(FONTE, 13),
                      command=lambda: None).pack(side="left")


if __name__ == "__main__":
    app = App()
    app.mainloop()
