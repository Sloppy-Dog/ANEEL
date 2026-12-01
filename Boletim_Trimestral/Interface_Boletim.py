# -*- coding: utf-8 -*-
"""
Interface gráfica do Boletim Trimestral - Projetos Cadastrados e Finalizados.

Explica o que o programa faz e guia o usuário em três passos:
  1. escolher o Log de Inclusão do mês;
  2. escolher o Relatório por Empresa do OPEE;
  3. escolher a pasta onde os arquivos de saída serão gravados.

O processamento é feito por Coleta_Iniciados_Finalizados.processar().

Uso:
    python Interface_Boletim.py
"""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
from Coleta_Iniciados_Finalizados import (  # noqa: E402
    PADRAO_FINALIZADO, PADRAO_INICIADO, STATUS_FINALIZADO, STATUS_INICIADO, processar)

TITULO = "Boletim Trimestral – Projetos Cadastrados e Finalizados"

EXPLICACAO = (
    "Este programa cruza o Log de Inclusão de um mês com o Relatório por Empresa do OPEE "
    "e gera duas planilhas Excel:\n"
    f"   •  Projetos Cadastrados – arquivo {PADRAO_INICIADO} e Status \"{STATUS_INICIADO}\". "
    f"Não conta quem também enviou {PADRAO_FINALIZADO} no mesmo mês (é só nova versão da proposta).\n"
    f"   •  Projetos Finalizados – arquivo {PADRAO_FINALIZADO} e Status \"{STATUS_FINALIZADO}\".\n"
    "   •  Pendências (nas duas planilhas) – enviaram o relatório final, mas o Status continua "
    f"\"{STATUS_INICIADO}\". Mostra os arquivos que faltaram no mês.\n"
    "Registros do log sem código de projeto (Chamadas Públicas) são descartados, e cada projeto "
    "aparece uma única vez em cada lista."
)

# Cores
AZUL = "#123B66"
AZUL_CLARO = "#E8EEF5"
CINZA = "#5B6573"
VERDE = "#1E7B3A"
VERMELHO = "#B3261E"
FUNDO = "#F7F9FB"


class InterfaceBoletim(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(TITULO)
        self.configure(bg=FUNDO)
        self.minsize(820, 720)

        self.var_log = tk.StringVar()
        self.var_rel = tk.StringVar()
        self.var_saida = tk.StringVar()
        self.saida_escolhida = False  # se o usuário mudou a pasta, não sobrescreve
        self.ultima_saida: Path | None = None

        self._estilos()
        self._monta_tela()
        for v in (self.var_log, self.var_rel, self.var_saida):
            v.trace_add("write", lambda *_: self._atualiza_botao())
        self._atualiza_botao()

    # ------------------------------------------------------------ aparência
    def _estilos(self) -> None:
        st = ttk.Style(self)
        if "clam" in st.theme_names():
            st.theme_use("clam")
        base = ("Segoe UI", 10) if sys.platform.startswith("win") else ("TkDefaultFont", 10)
        fam = base[0]
        st.configure(".", background=FUNDO, font=base)
        st.configure("Titulo.TLabel", font=(fam, 15, "bold"), foreground=AZUL, background=FUNDO)
        st.configure("Sub.TLabel", foreground=CINZA, background=FUNDO)
        st.configure("Passo.TLabelframe", background=FUNDO, bordercolor="#C9D3DE")
        st.configure("Passo.TLabelframe.Label", font=(fam, 10, "bold"), foreground=AZUL, background=FUNDO)
        st.configure("Dica.TLabel", foreground=CINZA, background=FUNDO, font=(fam, 9))
        st.configure("Primario.TButton", font=(fam, 11, "bold"), foreground="white",
                     background=AZUL, padding=(18, 8), borderwidth=0)
        st.map("Primario.TButton",
               background=[("disabled", "#9AA9BA"), ("active", "#0D2C4D")],
               foreground=[("disabled", "#EEF2F6")])
        st.configure("TButton", padding=(10, 4))
        st.configure("Horizontal.TProgressbar", troughcolor=AZUL_CLARO, background=AZUL)

    def _monta_tela(self) -> None:
        raiz = ttk.Frame(self, padding=(20, 16, 20, 16))
        raiz.pack(fill="both", expand=True)
        raiz.columnconfigure(0, weight=1)

        ttk.Label(raiz, text=TITULO, style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(raiz, text="Programa de Eficiência Energética – coleta mensal para o boletim",
                  style="Sub.TLabel").grid(row=1, column=0, sticky="w", pady=(0, 10))

        # O que o programa faz
        caixa = tk.Frame(raiz, bg=AZUL_CLARO, highlightthickness=0)
        caixa.grid(row=2, column=0, sticky="ew", pady=(0, 12))
        tk.Label(caixa, text="O que este programa faz", bg=AZUL_CLARO, fg=AZUL,
                 font=(self._fam(), 10, "bold")).pack(anchor="w", padx=12, pady=(8, 2))
        self.lbl_explica = tk.Label(caixa, text=EXPLICACAO, bg=AZUL_CLARO, fg="#1F2933",
                                    justify="left", anchor="w", font=(self._fam(), 9))
        self.lbl_explica.pack(fill="x", padx=12, pady=(0, 10))
        caixa.bind("<Configure>", lambda e: self.lbl_explica.configure(wraplength=e.width - 28))

        # Passos
        self._passo(raiz, 3, "1. Inclua o arquivo de Log de Inclusão",
                    "Planilha do mês exportada do OPEE (colunas Data, Código do Projeto, Ação…).",
                    self.var_log, self._escolhe_log)
        self._passo(raiz, 4, "2. Inclua o arquivo de Relatório por Empresa",
                    "Relatório geral do OPEE. Vale para qualquer mês, mesmo que o nome traga um mês.",
                    self.var_rel, self._escolhe_rel)
        self._passo(raiz, 5, "3. Escolha onde guardar os arquivos de saída",
                    "Por padrão, a mesma pasta do Log. Arquivos com o mesmo nome são substituídos.",
                    self.var_saida, self._escolhe_saida, botao="Escolher pasta…")

        # Ação
        acao = ttk.Frame(raiz)
        acao.grid(row=6, column=0, sticky="ew", pady=(6, 6))
        acao.columnconfigure(1, weight=1)
        self.btn_gerar = ttk.Button(acao, text="Gerar planilhas", style="Primario.TButton",
                                    command=self._gerar)
        self.btn_gerar.grid(row=0, column=0, sticky="w")
        self.barra = ttk.Progressbar(acao, mode="indeterminate", length=200)
        self.barra.grid(row=0, column=1, sticky="ew", padx=12)
        self.barra.grid_remove()
        self.btn_abrir = ttk.Button(acao, text="Abrir pasta de saída", command=self._abrir_pasta,
                                    state="disabled")
        self.btn_abrir.grid(row=0, column=2, sticky="e")

        self.lbl_status = ttk.Label(raiz, text="Preencha os passos 1 e 2 para começar.",
                                    style="Dica.TLabel")
        self.lbl_status.grid(row=7, column=0, sticky="w", pady=(0, 4))

        # Resultado
        quadro = ttk.LabelFrame(raiz, text="Resultado", style="Passo.TLabelframe", padding=(8, 6))
        quadro.grid(row=8, column=0, sticky="nsew")
        raiz.rowconfigure(8, weight=1)
        quadro.columnconfigure(0, weight=1)
        quadro.rowconfigure(0, weight=1)
        self.txt = tk.Text(quadro, height=12, wrap="word", relief="flat", bg="white",
                           font=("Consolas", 9) if sys.platform.startswith("win") else ("TkFixedFont", 9),
                           padx=8, pady=6, state="disabled")
        self.txt.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(quadro, command=self.txt.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.tag_configure("titulo", foreground=AZUL, font=(self._fam(), 10, "bold"))
        self.txt.tag_configure("ok", foreground=VERDE, font=(self._fam(), 10, "bold"))
        self.txt.tag_configure("erro", foreground=VERMELHO, font=(self._fam(), 10, "bold"))
        self.txt.tag_configure("destaque", font=(self._fam(), 10, "bold"))

    def _fam(self) -> str:
        return "Segoe UI" if sys.platform.startswith("win") else "TkDefaultFont"

    def _passo(self, pai, linha, titulo, dica, var, comando, botao="Procurar…") -> None:
        f = ttk.LabelFrame(pai, text=titulo, style="Passo.TLabelframe", padding=(10, 4, 10, 8))
        f.grid(row=linha, column=0, sticky="ew", pady=(0, 8))
        f.columnconfigure(0, weight=1)
        ttk.Label(f, text=dica, style="Dica.TLabel").grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Entry(f, textvariable=var).grid(row=1, column=0, sticky="ew", pady=(4, 0), ipady=2)
        ttk.Button(f, text=botao, command=comando).grid(row=1, column=1, padx=(8, 0), pady=(4, 0))

    # ------------------------------------------------------------ escolhas
    def _pasta_inicial(self) -> str:
        for v in (self.var_log, self.var_rel):
            if v.get().strip():
                return str(Path(v.get().strip()).parent)
        return str(Path.home())

    def _escolhe_xlsx(self, titulo: str) -> str:
        return filedialog.askopenfilename(
            parent=self, title=titulo, initialdir=self._pasta_inicial(),
            filetypes=[("Planilhas Excel", "*.xlsx"), ("Todos os arquivos", "*.*")])

    def _escolhe_log(self) -> None:
        f = self._escolhe_xlsx("Selecione o LOG DE INCLUSÃO do mês")
        if f:
            self.var_log.set(f)
            if not self.saida_escolhida:
                self.var_saida.set(str(Path(f).parent))

    def _escolhe_rel(self) -> None:
        f = self._escolhe_xlsx("Selecione o RELATÓRIO POR EMPRESA (OPEE)")
        if f:
            self.var_rel.set(f)

    def _escolhe_saida(self) -> None:
        d = filedialog.askdirectory(parent=self, title="Pasta para os arquivos de saída",
                                    initialdir=self.var_saida.get() or self._pasta_inicial())
        if d:
            self.saida_escolhida = True
            self.var_saida.set(d)

    def _atualiza_botao(self) -> None:
        pronto = bool(self.var_log.get().strip() and self.var_rel.get().strip())
        self.btn_gerar.configure(state="normal" if pronto else "disabled")
        if pronto and not getattr(self, "_rodando", False):
            self.lbl_status.configure(text="Tudo pronto. Clique em “Gerar planilhas”.")

    # ------------------------------------------------------------ execução
    def _gerar(self) -> None:
        log = Path(self.var_log.get().strip())
        rel = Path(self.var_rel.get().strip())
        saida = self.var_saida.get().strip()
        saida = Path(saida) if saida else log.parent
        if log.resolve() == rel.resolve():
            messagebox.showwarning(TITULO, "O Log e o Relatório são o mesmo arquivo. "
                                           "Escolha os dois arquivos diferentes.", parent=self)
            return

        self._rodando = True
        self.btn_gerar.configure(state="disabled")
        self.btn_abrir.configure(state="disabled")
        self.barra.grid()
        self.barra.start(12)
        self.lbl_status.configure(text="Processando… isso pode levar alguns segundos.")
        self._escreve([("Processando…\n", None)])

        def trabalho():
            try:
                r = processar(log, rel, saida)
                self.after(0, self._concluido, r, None)
            except Exception as e:  # mostra qualquer erro na tela
                self.after(0, self._concluido, None, e)

        threading.Thread(target=trabalho, daemon=True).start()

    def _concluido(self, r: dict | None, erro: Exception | None) -> None:
        self._rodando = False
        self.barra.stop()
        self.barra.grid_remove()
        self._atualiza_botao()
        if erro:
            self.lbl_status.configure(text="Não foi possível gerar as planilhas.")
            self._escreve([("Erro\n", "erro"), (f"{erro}\n", None)])
            messagebox.showerror(TITULO, str(erro), parent=self)
            return

        self.ultima_saida = r["arquivos"][0].parent
        self.btn_abrir.configure(state="normal")
        self.lbl_status.configure(text=f"Concluído – {r['periodo']}.")
        partes = [
            (f"Concluído – {r['periodo']}\n\n", "ok"),
            (f"Projetos cadastrados: {r['cadastrados']}\n", "destaque"),
            (f"Projetos finalizados: {r['finalizados']}\n", "destaque"),
            (f"Pendências: {len(r['pendencias'])}\n", "destaque"),
        ]
        for _, p in r["pendencias"].iterrows():
            partes.append((f"   • {p['Codigo do Projeto']} ({p['Distribuidora']}) – faltam no mês: "
                           f"{p['Arquivos faltantes no mês'] or 'nenhum'}\n", None))
        partes.append(("\nResumo\n", "titulo"))
        for k, v in r["resumo"].items():
            partes.append((f"   {k}: {v}\n", None))
        partes.append(("\nArquivos gerados\n", "titulo"))
        for f in r["arquivos"]:
            partes.append((f"   {f}\n", None))
        self._escreve(partes)

    def _escreve(self, partes) -> None:
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        for texto, tag in partes:
            self.txt.insert("end", texto, tag or ())
        self.txt.configure(state="disabled")

    def _abrir_pasta(self) -> None:
        if not self.ultima_saida:
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.ultima_saida)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(self.ultima_saida)])
            else:
                subprocess.Popen(["xdg-open", str(self.ultima_saida)])
        except Exception as e:
            messagebox.showerror(TITULO, f"Não foi possível abrir a pasta:\n{e}", parent=self)


def abrir_interface() -> None:
    app = InterfaceBoletim()
    app.geometry("900x880")
    app.mainloop()


if __name__ == "__main__":
    abrir_interface()
