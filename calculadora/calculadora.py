import ast
import json
import operator
import os
import re
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox

import customtkinter as ctk

# exportação é opcional, se a lib não tiver o botão só avisa
try:
    from fpdf import FPDF
    TEM_PDF = True
except ImportError:
    TEM_PDF = False

try:
    import openpyxl
    TEM_EXCEL = True
except ImportError:
    TEM_EXCEL = False

# salva ao lado do script, não importa de onde você abrir
PASTA = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_DADOS = os.path.join(PASTA, "based_calc_dados.json")

FONTE = "Segoe UI"
OPERADORES = "+-×÷"
LIMITE_EXPRESSAO = 40
LIMITE_HISTORICO = 200

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

TEMAS = {
    "Escuro":   {"fundo": "#0a0f1d", "tela": "#111827", "btn_num": "#1e293b", "btn_op": "#2563eb", "btn_limpar": "#3b82f6", "texto": "#ffffff"},
    "Claro":    {"fundo": "#f1f5f9", "tela": "#ffffff", "btn_num": "#e2e8f0", "btn_op": "#2563eb", "btn_limpar": "#3b82f6", "texto": "#0f172a"},
    "Azul":     {"fundo": "#040d21", "tela": "#0a1938", "btn_num": "#132a57", "btn_op": "#0284c7", "btn_limpar": "#38bdf8", "texto": "#f0f9ff"},
    "Vermelho": {"fundo": "#170606", "tela": "#260b0b", "btn_num": "#3f1313", "btn_op": "#dc2626", "btn_limpar": "#f87171", "texto": "#fef2f2"},
    "Amarelo":  {"fundo": "#171204", "tela": "#261e08", "btn_num": "#3d300e", "btn_op": "#ca8a04", "btn_limpar": "#facc15", "texto": "#fefce8"},
    "Verde":    {"fundo": "#04140b", "tela": "#092415", "btn_num": "#103b23", "btn_op": "#16a34a", "btn_limpar": "#4ade80", "texto": "#f0fdf4"},
    "Roxo":     {"fundo": "#10061c", "tela": "#1c0c2e", "btn_num": "#2e154a", "btn_op": "#7c3aed", "btn_limpar": "#a78bfa", "texto": "#f5f3ff"},
    "Rosa":     {"fundo": "#1a0612", "tela": "#2b0b1e", "btn_num": "#451230", "btn_op": "#db2777", "btn_limpar": "#f472b6", "texto": "#fdf2f8"},
    "Laranja":  {"fundo": "#170b04", "tela": "#261308", "btn_num": "#40200e", "btn_op": "#ea580c", "btn_limpar": "#fb923c", "texto": "#fff7ed"},
    "Cinza":    {"fundo": "#0d0d0d", "tela": "#171717", "btn_num": "#262626", "btn_op": "#525252", "btn_limpar": "#737373", "texto": "#fafafa"},
}


# ---------- cores ----------

def hex_para_rgb(cor):
    cor = cor.lstrip("#")
    return [int(cor[i:i + 2], 16) for i in (0, 2, 4)]


def rgb_para_hex(rgb):
    return "#{:02x}{:02x}{:02x}".format(*rgb)


def ajustar_brilho(cor, fator):
    return rgb_para_hex([max(0, min(255, int(c * fator))) for c in hex_para_rgb(cor)])


def interpolar_cor(c1, c2, t):
    a, b = hex_para_rgb(c1), hex_para_rgb(c2)
    return rgb_para_hex([int(a[i] + (b[i] - a[i]) * t) for i in range(3)])


def luminancia(cor):
    r, g, b = hex_para_rgb(cor)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255


# texto escuro em fundo claro e vice-versa, assim nunca fica ilegível
def cor_texto(fundo):
    return "#0b1220" if luminancia(fundo) > 0.55 else "#ffffff"


def cor_hover(cor):
    return ajustar_brilho(cor, 1.2 if luminancia(cor) < 0.55 else 0.9)


def cor_flash(cor):
    return ajustar_brilho(cor, 1.45 if luminancia(cor) < 0.55 else 0.75)


def montar_cores(nome):
    c = dict(TEMAS[nome])
    c["btn_fn"] = interpolar_cor(c["btn_num"], c["btn_limpar"], 0.30)
    c["btn_igual"] = c["btn_limpar"]
    for tipo in ("num", "op", "fn", "igual"):
        c[f"txt_{tipo}"] = cor_texto(c[f"btn_{tipo}"])
        c[f"hover_{tipo}"] = cor_hover(c[f"btn_{tipo}"])
    c["sutil"] = interpolar_cor(c["texto"], c["tela"], 0.45)
    c["previa"] = c["btn_limpar"]
    c["borda"] = interpolar_cor(c["tela"], c["texto"], 0.15)
    c["aba_sel"] = interpolar_cor(c["tela"], c["btn_op"], 0.35)
    c["perigo"] = "#dc2626"
    c["perigo_hover"] = "#b91c1c"
    c["txt_perigo"] = "#ffffff"
    return c


# ---------- avaliação segura (sem eval) ----------

CONTAS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}


def avaliar_no(no):
    if isinstance(no, ast.Expression):
        return avaliar_no(no.body)
    if isinstance(no, ast.Constant) and isinstance(no.value, (int, float)) and not isinstance(no.value, bool):
        return no.value
    if isinstance(no, ast.BinOp) and type(no.op) in CONTAS:
        return CONTAS[type(no.op)](avaliar_no(no.left), avaliar_no(no.right))
    if isinstance(no, ast.UnaryOp) and isinstance(no.op, (ast.UAdd, ast.USub)):
        v = avaliar_no(no.operand)
        return -v if isinstance(no.op, ast.USub) else v
    raise ValueError("expressão inválida")


class Calculadora(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Calculadora")
        self.geometry("420x680")
        self.minsize(360, 560)

        self.expressao = ""
        self.ultima_operacao = ""
        self.fixada = False
        self.tema_atual = "Escuro"
        self.limpar_proximo = False   # depois do "=", o próximo número começa do zero
        self.fade_job = None
        self.menu_aberto = False
        self.historico = []
        self.estilos = []             # (widget, {opção: chave da cor}) pra recolorir ao trocar de tema
        self.cores = montar_cores("Escuro")

        self.carregar_dados()
        self.configure(fg_color=self.cores["fundo"])
        self.construir_interface()
        self.vincular_teclado()
        self.atualizar_lista_historico()

    # ---------- dados ----------

    def carregar_dados(self):
        if not os.path.exists(ARQUIVO_DADOS):
            return
        try:
            with open(ARQUIVO_DADOS, "r", encoding="utf-8") as f:
                dados = json.load(f)
        except (OSError, ValueError):
            return
        if not isinstance(dados, dict):
            return

        itens = dados.get("historico", [])
        if isinstance(itens, list):
            self.historico = [
                {k: str(h.get(k, "")) for k in ("data", "operacao", "resultado", "nota")}
                for h in itens if isinstance(h, dict)
            ][:LIMITE_HISTORICO]

        tema = dados.get("tema_atual", "Escuro")
        if tema in TEMAS:
            self.tema_atual = tema
        self.cores = montar_cores(self.tema_atual)
        ctk.set_appearance_mode("Light" if self.tema_atual == "Claro" else "Dark")

    def salvar_dados(self):
        try:
            with open(ARQUIVO_DADOS, "w", encoding="utf-8") as f:
                json.dump({"historico": self.historico, "tema_atual": self.tema_atual}, f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    # ---------- estilo ----------

    def reg(self, widget, **opcoes):
        """Aplica as cores e guarda o widget pra recolorir quando o tema mudar."""
        self.estilos.append((widget, opcoes))
        widget.configure(**{k: self.cores[v] for k, v in opcoes.items()})
        return widget

    def estilo_abas(self):
        c = self.cores
        self.abas.configure(
            fg_color=c["fundo"],
            segmented_button_fg_color=c["tela"],
            segmented_button_selected_color=c["aba_sel"],
            segmented_button_selected_hover_color=c["aba_sel"],
            segmented_button_unselected_color=c["tela"],
            segmented_button_unselected_hover_color=c["btn_num"],
            text_color=c["texto"],
        )

    def estilo_fixar(self):
        c = self.cores
        tipo = "op" if self.fixada else "fn"
        self.btn_fixar.configure(
            text="📌 Fixada" if self.fixada else "📌 Fixar",
            fg_color=c[f"btn_{tipo}"], hover_color=c[f"hover_{tipo}"], text_color=c[f"txt_{tipo}"],
        )

    def aplicar_cores_interface(self):
        if self.fade_job:
            self.after_cancel(self.fade_job)
            self.fade_job = None

        self.configure(fg_color=self.cores["fundo"])

        vivos = []
        for widget, opcoes in self.estilos:
            try:
                if not widget.winfo_exists():
                    continue
                widget.configure(**{k: self.cores[v] for k, v in opcoes.items()})
                vivos.append((widget, opcoes))
            except Exception:
                continue   # widget já foi destruído
        self.estilos = vivos

        self.estilo_abas()
        self.estilo_fixar()
        self.atualizar_lista_historico()
        if self.menu_aberto:
            self.depois(self.montar_conteudo_lateral)

    def depois(self, funcao):
        # evita destruir um botão dentro do próprio clique
        self.after(120, funcao)

    # ---------- animações ----------

    def animar_clique(self, btn, tipo, i=0):
        if i > 8:
            return
        base = self.cores[f"btn_{tipo}"]
        try:
            btn.configure(fg_color=interpolar_cor(cor_flash(base), base, i / 8))
        except tk.TclError:
            return
        self.after(20, lambda: self.animar_clique(btn, tipo, i + 1))

    def efeito_fade_display(self, i=0):
        if i == 0 and self.fade_job:
            self.after_cancel(self.fade_job)
        try:
            self.lbl_principal.configure(text_color=interpolar_cor(self.cores["sutil"], self.cores["texto"], i / 8))
        except tk.TclError:
            return
        if i < 8:
            self.fade_job = self.after(18, lambda: self.efeito_fade_display(i + 1))
        else:
            self.fade_job = None

    # ---------- interface ----------

    def construir_interface(self):
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        barra = ctk.CTkFrame(self, fg_color="transparent")
        barra.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 0))

        self.btn_menu = self.reg(
            ctk.CTkButton(barra, text="☰  Temas", width=96, height=32, corner_radius=16,
                          font=(FONTE, 13, "bold"), command=self.alternar_menu_lateral),
            fg_color="btn_fn", hover_color="hover_fn", text_color="txt_fn")
        self.btn_menu.pack(side="left")

        self.btn_fixar = ctk.CTkButton(barra, text="📌 Fixar", width=96, height=32, corner_radius=16,
                                       font=(FONTE, 13, "bold"), command=self.alternar_fixar)
        self.btn_fixar.pack(side="left", padx=8)
        self.estilo_fixar()

        self.container = ctk.CTkFrame(self, fg_color="transparent")
        self.container.grid(row=1, column=0, sticky="nsew", padx=10, pady=(6, 10))
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)

        self.abas = ctk.CTkTabview(self.container, corner_radius=18, border_width=0)
        self.abas.grid(row=0, column=0, sticky="nsew")
        self.tab_calc = self.abas.add("Calculadora")
        self.tab_hist = self.abas.add("Histórico")
        self.estilo_abas()

        self.frame_calc = ctk.CTkFrame(self.tab_calc, fg_color="transparent")
        self.frame_calc.pack(fill="both", expand=True)
        self.montar_calculadora()
        self.montar_aba_historico()

        # painel de temas fica por cima da calculadora, na mesma janela
        self.painel_lateral = self.reg(
            ctk.CTkFrame(self.container, width=210, corner_radius=16, border_width=1),
            fg_color="tela", border_color="borda")
        self.painel_lateral.grid_propagate(False)
        self.painel_lateral.grid_columnconfigure(0, weight=1)

    def alternar_menu_lateral(self):
        if self.menu_aberto:
            self.painel_lateral.grid_forget()
            self.menu_aberto = False
        else:
            self.painel_lateral.grid(row=0, column=0, sticky="nsw", padx=4, pady=4)
            self.painel_lateral.tkraise()
            self.montar_conteudo_lateral()
            self.menu_aberto = True

    def montar_conteudo_lateral(self):
        for w in self.painel_lateral.winfo_children():
            w.destroy()

        topo = ctk.CTkFrame(self.painel_lateral, fg_color="transparent")
        topo.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))
        self.reg(ctk.CTkLabel(topo, text="Temas", font=(FONTE, 16, "bold")), text_color="texto").pack(side="left")
        self.reg(
            ctk.CTkButton(topo, text="✕", width=28, height=28, corner_radius=14, command=self.alternar_menu_lateral),
            fg_color="perigo", hover_color="perigo_hover", text_color="txt_perigo").pack(side="right")

        lista = ctk.CTkFrame(self.painel_lateral, fg_color="transparent")
        lista.grid(row=1, column=0, sticky="nsew", padx=10, pady=4)

        # cada botão já aparece com as cores do próprio tema; o ativo tem ✓ e borda grossa
        for nome, tema in TEMAS.items():
            ativo = nome == self.tema_atual
            ctk.CTkButton(
                lista, text=("✓  " if ativo else "     ") + nome, anchor="w", height=34, corner_radius=12,
                fg_color=tema["tela"], hover_color=tema["btn_num"], text_color=tema["texto"],
                border_width=3 if ativo else 1, border_color=tema["btn_op"],
                font=(FONTE, 13, "bold" if ativo else "normal"),
                command=lambda n=nome: self.mudar_tema(n),
            ).pack(fill="x", pady=3)

    def mudar_tema(self, nome):
        if nome not in TEMAS:
            return
        self.tema_atual = nome
        self.cores = montar_cores(nome)
        ctk.set_appearance_mode("Light" if nome == "Claro" else "Dark")
        self.aplicar_cores_interface()
        self.salvar_dados()

    def montar_calculadora(self):
        self.frame_calc.grid_columnconfigure(0, weight=1)
        self.frame_calc.grid_rowconfigure(1, weight=1)

        # visor
        self.frame_visor = self.reg(ctk.CTkFrame(self.frame_calc, corner_radius=20), fg_color="tela")
        self.frame_visor.grid(row=0, column=0, sticky="ew", padx=4, pady=(4, 10))
        self.frame_visor.grid_columnconfigure(0, weight=1)

        topo = ctk.CTkFrame(self.frame_visor, fg_color="transparent")
        topo.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 0))
        topo.grid_columnconfigure(0, weight=1)

        self.lbl_ultima = self.reg(ctk.CTkLabel(topo, text="", font=(FONTE, 13), anchor="w"), text_color="sutil")
        self.lbl_ultima.grid(row=0, column=0, sticky="w")

        for col, (txt, cmd) in enumerate((("Copiar", self.copiar_valor), ("Colar", self.colar_valor)), start=1):
            b = self.reg(
                ctk.CTkButton(topo, text=txt, width=56, height=24, corner_radius=12, font=(FONTE, 11), command=cmd),
                fg_color="btn_fn", hover_color="hover_fn", text_color="txt_fn")
            b.grid(row=0, column=col, padx=(6, 0))

        self.fonte_visor = ctk.CTkFont(family=FONTE, size=44, weight="bold")
        self.lbl_principal = self.reg(
            ctk.CTkLabel(self.frame_visor, text="0", font=self.fonte_visor, anchor="e"), text_color="texto")
        self.lbl_principal.grid(row=1, column=0, sticky="ew", padx=16, pady=(6, 0))

        self.lbl_previa = self.reg(
            ctk.CTkLabel(self.frame_visor, text="", font=(FONTE, 16), anchor="e"), text_color="previa")
        self.lbl_previa.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 12))

        # botões
        self.frame_botoes = ctk.CTkFrame(self.frame_calc, fg_color="transparent")
        self.frame_botoes.grid(row=1, column=0, sticky="nsew", padx=2, pady=2)
        for r in range(6):
            self.frame_botoes.grid_rowconfigure(r, weight=1)
        for c in range(4):
            self.frame_botoes.grid_columnconfigure(c, weight=1)

        def num(d):
            return (d, "num", lambda: self.inserir(d))

        def op(simbolo, valor):
            return (simbolo, "op", lambda: self.inserir(valor))

        layout = [
            [("C", "fn", self.limpar_tudo), ("⌫", "fn", self.apagar_um),
             ("(", "fn", lambda: self.inserir("(")), (")", "fn", lambda: self.inserir(")"))],
            [("≈ 0,00", "fn", self.arredondar_valor), ("±", "fn", self.inverter_sinal),
             op("÷", "÷"), op("×", "×")],
            [num("7"), num("8"), num("9"), op("−", "-")],
            [num("4"), num("5"), num("6"), op("+", "+")],
            [num("1"), num("2"), num("3"), ("=", "igual", self.calcular)],
            [num("0"), num(",")],
        ]
        tamanho_fonte = {"num": 24, "op": 30, "fn": 18, "igual": 32}

        for r, linha in enumerate(layout):
            for c, (texto, tipo, cmd) in enumerate(linha):
                tam = 14 if texto == "≈ 0,00" else tamanho_fonte[tipo]
                btn = ctk.CTkButton(self.frame_botoes, text=texto, corner_radius=20, font=(FONTE, tam, "bold"))
                self.reg(btn, fg_color=f"btn_{tipo}", hover_color=f"hover_{tipo}", text_color=f"txt_{tipo}")
                btn.configure(command=lambda b=btn, t=tipo, fn=cmd: self.clicar(b, t, fn))

                if texto == "=":
                    btn.grid(row=r, column=c, rowspan=2, sticky="nsew", padx=4, pady=4)
                elif texto == "0":
                    btn.grid(row=r, column=0, columnspan=2, sticky="nsew", padx=4, pady=4)
                elif texto == ",":
                    btn.grid(row=r, column=2, sticky="nsew", padx=4, pady=4)
                else:
                    btn.grid(row=r, column=c, sticky="nsew", padx=4, pady=4)

    def clicar(self, btn, tipo, funcao):
        self.animar_clique(btn, tipo)
        funcao()

    def montar_aba_historico(self):
        self.tab_hist.grid_columnconfigure(0, weight=1)
        self.tab_hist.grid_rowconfigure(1, weight=1)

        barra = ctk.CTkFrame(self.tab_hist, fg_color="transparent")
        barra.grid(row=0, column=0, sticky="ew", padx=4, pady=(4, 6))

        for txt, cmd in (("📄 PDF", self.exportar_pdf), ("📊 Excel", self.exportar_excel)):
            self.reg(
                ctk.CTkButton(barra, text=txt, width=88, height=30, corner_radius=15, font=(FONTE, 12, "bold"), command=cmd),
                fg_color="btn_op", hover_color="hover_op", text_color="txt_op").pack(side="left", padx=(0, 6))

        self.reg(
            ctk.CTkButton(barra, text="🗑️ Limpar", width=88, height=30, corner_radius=15, font=(FONTE, 12, "bold"),
                          command=self.limpar_historico),
            fg_color="perigo", hover_color="perigo_hover", text_color="txt_perigo").pack(side="right")

        self.scroll_hist = self.reg(ctk.CTkScrollableFrame(self.tab_hist, corner_radius=14), fg_color="tela")
        self.scroll_hist.grid(row=1, column=0, sticky="nsew", padx=4, pady=4)

    # ---------- cálculo ----------

    def avaliar_seguro(self, expr):
        e = expr.replace(",", ".").replace("×", "*").replace("÷", "/")
        if not e or not set(e) <= set("0123456789+-*/(). "):
            return None

        e = re.sub(r"(?<![\d.])0+(?=\d)", "", e)      # 007 -> 7 (python não aceita zero à esquerda)
        e = re.sub(r"(?<=[\d)])\(", "*(", e)          # 2(3) e (2)(3)
        e = re.sub(r"\)(?=[\d.])", ")*", e)           # (2)3
        e += ")" * max(0, e.count("(") - e.count(")"))  # fecha parênteses abertos

        try:
            valor = avaliar_no(ast.parse(e.strip(), mode="eval"))
        except (SyntaxError, ValueError, ZeroDivisionError, OverflowError, RecursionError, MemoryError):
            return None

        if isinstance(valor, float):
            if valor != valor or valor in (float("inf"), float("-inf")):
                return None
            valor = round(valor, 10)
            if valor.is_integer():
                valor = int(valor)
        return valor

    def formatar_br(self, valor):
        if isinstance(valor, str):
            return valor
        texto = f"{valor:.10f}".rstrip("0").rstrip(".") if isinstance(valor, float) else str(valor)
        if texto in ("", "-0"):
            texto = "0"
        return texto.replace(".", ",")

    def mostrar(self, texto):
        n = len(texto)
        tam = 44 if n <= 9 else 34 if n <= 13 else 26 if n <= 18 else 20 if n <= 26 else 16
        self.fonte_visor.configure(size=tam)
        self.lbl_principal.configure(text=texto)

    def atualizar_visor(self, animar=True):
        e = self.expressao
        self.mostrar(e if e else "0")
        if animar:
            self.efeito_fade_display()

        prev = None
        if re.search(r"(?<=[\d)])[+\-×÷]", e) or "(" in e:
            prev = self.avaliar_seguro(e)
        self.lbl_previa.configure(text=f"= {self.formatar_br(prev)}" if prev is not None else "")

    def inserir(self, ch):
        if self.limpar_proximo:
            if ch in "0123456789(,":
                self.expressao = ""
            self.limpar_proximo = False

        e = self.expressao
        if len(e) >= LIMITE_EXPRESSAO:
            return

        if ch in OPERADORES:
            if e == "" or e.endswith("("):
                if ch != "-":
                    return
            elif e[-1] in OPERADORES:
                if not (ch == "-" and e[-1] in "×÷"):    # 5×-3 pode, o resto troca o operador
                    e = e.rstrip(OPERADORES)
                    if (e == "" or e.endswith("(")) and ch != "-":
                        return
            e += ch
        elif ch == ",":
            trecho = re.search(r"[\d,]*$", e).group(0)
            if "," in trecho:
                return
            if trecho == "":
                e += "0"
            e += ","
        elif ch == "(":
            e += ch
        elif ch == ")":
            if e.count("(") <= e.count(")") or not e or e[-1] in OPERADORES + "(":
                return
            e += ch
        elif ch in "0123456789":
            if re.search(r"(?<![\d,])0$", e):   # evita 05, 007...
                e = e[:-1]
            e += ch
        else:
            return

        self.expressao = e
        self.atualizar_visor(animar=True)

    def limpar_tudo(self):
        self.expressao = ""
        self.limpar_proximo = False
        self.lbl_ultima.configure(text="")
        self.lbl_previa.configure(text="")
        self.mostrar("0")

    def apagar_um(self):
        self.expressao = self.expressao[:-1]
        self.limpar_proximo = False
        self.atualizar_visor(animar=False)

    def inverter_sinal(self):
        # inverte só o último número, não a expressão toda
        e = self.expressao
        if not e:
            return
        m = re.search(r"\(-(\d+(?:,\d*)?)$", e)
        if m:
            e = e[:m.start()] + m.group(1)
        else:
            m = re.search(r"(\d+(?:,\d*)?)$", e)
            if not m:
                return
            antes = e[:m.start()]
            if antes == "":
                e = "-" + e
            elif antes == "-":
                e = m.group(1)
            else:
                e = antes + "(-" + m.group(1)
        self.expressao = e
        self.atualizar_visor(animar=True)

    def arredondar_valor(self):
        val = self.avaliar_seguro(self.expressao.rstrip(OPERADORES))
        if val is None:
            return
        val = 0 if abs(val) < 0.005 else val
        self.expressao = f"{float(val):.2f}".replace(".", ",")
        self.limpar_proximo = False
        self.atualizar_visor(animar=True)

    def calcular(self):
        expr = self.expressao.rstrip(OPERADORES)
        if not expr:
            return

        # easter egg do vegeta (pra adicionar outros é só copiar o if)
        if expr.replace(" ", "") in ("8000+1", "1+8000"):
            self.ultima_operacao = f"{expr} ="
            self.lbl_ultima.configure(text=self.ultima_operacao)
            self.mostrar("É de mais de 8 mil!")
            self.lbl_previa.configure(text="8001")
            self.efeito_fade_display()
            self.registrar_historico(expr, "8001")
            self.expressao, self.limpar_proximo = "8001", True
            return

        resultado = self.avaliar_seguro(expr)
        if resultado is None:
            self.mostrar("Erro")
            self.lbl_previa.configure(text="")
            self.expressao, self.limpar_proximo = "", True
            return

        texto = self.formatar_br(resultado)
        self.ultima_operacao = f"{expr} ="
        self.lbl_ultima.configure(text=self.ultima_operacao)
        self.mostrar(texto)
        self.lbl_previa.configure(text="")
        self.efeito_fade_display()

        self.registrar_historico(expr, texto)
        self.expressao, self.limpar_proximo = texto, True

    # ---------- copiar / colar / fixar ----------

    def copiar_valor(self):
        self.clipboard_clear()
        self.clipboard_append(self.expressao or "0")
        self.lbl_previa.configure(text="Copiado!")
        self.after(1200, lambda: self.atualizar_visor(animar=False))

    def colar_valor(self):
        try:
            bruto = self.clipboard_get().strip()
        except tk.TclError:
            return
        if "," in bruto:
            bruto = bruto.replace(".", "")    # 1.000,50 -> 1000,50
        mapa = {"*": "×", "/": "÷", ".": ","}
        for ch in bruto:
            ch = mapa.get(ch, ch)
            if ch in "0123456789+-×÷(),":
                self.inserir(ch)

    def alternar_fixar(self):
        self.fixada = not self.fixada
        self.attributes("-topmost", self.fixada)
        self.estilo_fixar()

    # ---------- histórico ----------

    def registrar_historico(self, op, res):
        self.historico.insert(0, {"data": datetime.now().strftime("%d/%m/%Y %H:%M"),
                                  "operacao": op, "resultado": res, "nota": ""})
        del self.historico[LIMITE_HISTORICO:]
        self.salvar_dados()
        self.atualizar_lista_historico()

    def atualizar_lista_historico(self):
        if not hasattr(self, "scroll_hist"):
            return
        c = self.cores

        for w in self.scroll_hist.winfo_children():
            w.destroy()

        if not self.historico:
            ctk.CTkLabel(self.scroll_hist, text="Nenhuma operação salva ainda.",
                         font=(FONTE, 13), text_color=c["sutil"]).pack(pady=20)
            return

        for idx, item in enumerate(self.historico):
            card = ctk.CTkFrame(self.scroll_hist, fg_color=c["btn_num"], corner_radius=12)
            card.pack(fill="x", padx=2, pady=4)

            ctk.CTkLabel(card, text=f"{item['operacao']} = {item['resultado']}", font=(FONTE, 14, "bold"),
                         text_color=c["txt_num"], anchor="w", justify="left", wraplength=300
                         ).pack(fill="x", padx=10, pady=(8, 0))
            ctk.CTkLabel(card, text=item["data"], font=(FONTE, 10), text_color=c["sutil"],
                         anchor="w").pack(fill="x", padx=10)

            base = ctk.CTkFrame(card, fg_color="transparent")
            base.pack(fill="x", padx=10, pady=(2, 8))
            nota = f"Nota: {item['nota']}" if item["nota"] else "Sem nota"
            ctk.CTkLabel(base, text=nota, font=(FONTE, 11), text_color=c["sutil"]).pack(side="left")

            ctk.CTkButton(base, text="🗑️", width=30, height=24, corner_radius=12,
                          fg_color=c["perigo"], hover_color=c["perigo_hover"], text_color=c["txt_perigo"],
                          command=lambda i=idx: self.apagar_item_historico(i)).pack(side="right", padx=(4, 0))
            ctk.CTkButton(base, text="Usar", width=44, height=24, corner_radius=12, font=(FONTE, 11, "bold"),
                          fg_color=c["btn_op"], hover_color=c["hover_op"], text_color=c["txt_op"],
                          command=lambda r=item["resultado"]: self.reutilizar_historico(r)).pack(side="right", padx=(4, 0))
            ctk.CTkButton(base, text="Nota", width=44, height=24, corner_radius=12, font=(FONTE, 11, "bold"),
                          fg_color=c["btn_fn"], hover_color=c["hover_fn"], text_color=c["txt_fn"],
                          command=lambda i=idx: self.editar_nota_historico(i)).pack(side="right")

    def reutilizar_historico(self, resultado):
        if self.limpar_proximo:
            self.expressao = ""
        self.limpar_proximo = False
        self.expressao += resultado
        self.atualizar_visor(animar=True)
        self.abas.set("Calculadora")

    def editar_nota_historico(self, idx):
        nova = ctk.CTkInputDialog(text="Digite uma nota:", title="Nota").get_input()
        if nova is not None and 0 <= idx < len(self.historico):
            self.historico[idx]["nota"] = nova.strip()
            self.salvar_dados()
            self.depois(self.atualizar_lista_historico)

    def apagar_item_historico(self, idx):
        if 0 <= idx < len(self.historico):
            self.historico.pop(idx)
            self.salvar_dados()
            self.depois(self.atualizar_lista_historico)

    def limpar_historico(self):
        if self.historico and messagebox.askyesno("Limpar", "Apagar todo o histórico?"):
            self.historico.clear()
            self.salvar_dados()
            self.atualizar_lista_historico()

    # ---------- exportar ----------

    def exportar_pdf(self):
        if not TEM_PDF:
            messagebox.showwarning("Aviso", "Instale fpdf2: pip install fpdf2")
            return
        if not self.historico:
            messagebox.showinfo("Aviso", "O histórico está vazio.")
            return
        caminho = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not caminho:
            return
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("helvetica", "B", 16)
        pdf.cell(0, 10, "Historico - Calculadora", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("helvetica", size=11)
        for item in self.historico:
            nota = f" | Nota: {item['nota']}" if item["nota"] else ""
            linha = f"[{item['data']}] {item['operacao']} = {item['resultado']}{nota}"
            # a fonte padrão do pdf só entende latin-1
            pdf.multi_cell(0, 8, linha.encode("latin-1", "replace").decode("latin-1"), new_x="LMARGIN", new_y="NEXT")
        pdf.output(caminho)
        messagebox.showinfo("Sucesso", "PDF exportado")

    def exportar_excel(self):
        if not TEM_EXCEL:
            messagebox.showwarning("Aviso", "Instale openpyxl: pip install openpyxl")
            return
        if not self.historico:
            messagebox.showinfo("Aviso", "O histórico está vazio.")
            return
        caminho = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not caminho:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Historico"
        ws.append(["Data/Hora", "Operacao", "Resultado", "Nota"])
        for item in self.historico:
            ws.append([item["data"], item["operacao"], item["resultado"], item["nota"]])
        wb.save(caminho)
        messagebox.showinfo("Sucesso", "Excel exportado")

    # ---------- teclado ----------

    def tecla(self, e):
        ch = {"*": "×", "x": "×", "X": "×", "/": "÷", ".": ","}.get(e.char, e.char)
        if ch and ch in "0123456789+-×÷(),":
            self.inserir(ch)

    def vincular_teclado(self):
        self.bind("<Key>", self.tecla)
        self.bind("<Return>", lambda e: self.calcular())
        self.bind("<KP_Enter>", lambda e: self.calcular())
        self.bind("<BackSpace>", lambda e: self.apagar_um())
        self.bind("<Escape>", lambda e: self.limpar_tudo())
        self.bind("<Control-c>", lambda e: self.copiar_valor())
        self.bind("<Control-v>", lambda e: self.colar_valor())


if __name__ == "__main__":
    app = Calculadora()
    app.mainloop()
