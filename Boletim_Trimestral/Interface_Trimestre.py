# -*- coding: utf-8 -*-
"""
Interface gráfica da Consolidação Trimestral do Boletim.

Explica o que o programa faz e guia o usuário em dois passos:
  1. incluir as seis planilhas mensais (Cadastrados e Finalizados de cada mês);
  2. escolher a pasta onde o arquivo do trimestre será gravado.

O processamento é feito por Consolida_Trimestre.processar().

Uso:
    python Interface_Trimestre.py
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
from Consolida_Trimestre import (  # noqa: E402
    avisos_cobertura, le_mensal, lista_planilhas, nome_mes, processar)

TITULO = "Boletim Trimestral – Consolidação do Trimestre"

EXPLICACAO = (
    "Este programa junta as seis planilhas mensais geradas pelo programa de coleta "
    "(Projetos_Cadastrados e Projetos_Finalizados de cada mês) e gera uma planilha Excel do trimestre:\n"
    "   •  Resumo – quantidades, investimento, energia, demanda e custo agregado, por mês e no trimestre.\n"
    "   •  Cadastrados e Finalizados – listas no formato do infográfico, com a linha SOMA e o custo agregado.\n"
    "   •  Por Distribuidora e Por Tipologia – totais de cada lista.\n"
    "   •  Pendências – só as que continuam sem solução no fim do trimestre.\n"
    "Projeto repetido em mais de um mês conta uma vez, no primeiro mês. Projeto cadastrado e "
    "finalizado no mesmo trimestre aparece nas duas listas."
)

AZUL = "#123B66"
AZUL_CLARO = "#E8EEF5"
CINZA = "#5B6573"
VERDE = "#1E7B3A"
VERMELHO = "#B3261E"
LARANJA = "#9A5B00"
FUNDO = "#F7F9FB"


class InterfaceTrimestre(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(TITULO)
        self.configure(bg=FUNDO)
        self.minsize(860, 760)

        self.arquivos: dict[str, dict] = {}   # caminho -> informações lidas
        self.var_saida = tk.StringVar()
        self.saida_escolhida = False
        self.ultimo_arquivo: Path | None = None
        self._rodando = False

        self._estilos()
        self._monta_tela()
        self._atualiza()

    # ------------------------------------------------------------ aparência
    def _fam(self) -> str:
        return "Segoe UI" if sys.platform.startswith("win") else "TkDefaultFont"

    def _estilos(self) -> None:
        st = ttk.Style(self)
        if "clam" in st.theme_names():
            st.theme_use("clam")
        fam = self._fam()
        st.configure(".", background=FUNDO, font=(fam, 10))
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
        st.configure("Treeview", rowheight=22, font=(fam, 9))
        st.configure("Treeview.Heading", font=(fam, 9, "bold"), foreground=AZUL)
        st.configure("Horizontal.TProgressbar", troughcolor=AZUL_CLARO, background=AZUL)

    def _monta_tela(self) -> None:
        raiz = ttk.Frame(self, padding=(20, 16, 20, 16))
        raiz.pack(fill="both", expand=True)
        raiz.columnconfigure(0, weight=1)
        fam = self._fam()

        ttk.Label(raiz, text=TITULO, style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(raiz, text="Programa de Eficiência Energética – consolidação para o boletim trimestral",
                  style="Sub.TLabel").grid(row=1, column=0, sticky="w", pady=(0, 10))

        caixa = tk.Frame(raiz, bg=AZUL_CLARO)
        caixa.grid(row=2, column=0, sticky="ew", pady=(0, 12))
        tk.Label(caixa, text="O que este programa faz", bg=AZUL_CLARO, fg=AZUL,
                 font=(fam, 10, "bold")).pack(anchor="w", padx=12, pady=(8, 2))
        explica = tk.Label(caixa, text=EXPLICACAO, bg=AZUL_CLARO, fg="#1F2933", justify="left",
                           anchor="w", font=(fam, 9))
        explica.pack(fill="x", padx=12, pady=(0, 10))
        caixa.bind("<Configure>", lambda e: explica.configure(wraplength=e.width - 28))

        # Passo 1 - planilhas mensais
        p1 = ttk.LabelFrame(raiz, text="1. Inclua as seis planilhas mensais", style="Passo.TLabelframe",
                            padding=(10, 4, 10, 8))
        p1.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        p1.columnconfigure(0, weight=1)
        ttk.Label(p1, text="Projetos_Cadastrados e Projetos_Finalizados dos três meses. "
                           "O tipo e o mês de cada arquivo são reconhecidos automaticamente.",
                  style="Dica.TLabel").grid(row=0, column=0, columnspan=2, sticky="w")
        self.tabela = ttk.Treeview(p1, columns=("mes", "tipo", "qtd", "arquivo"), show="headings",
                                   height=6, selectmode="extended")
        for col, txt, w, anc in (("mes", "Mês", 120, "w"), ("tipo", "Tipo", 100, "w"),
                                 ("qtd", "Projetos", 70, "e"), ("arquivo", "Arquivo", 420, "w")):
            self.tabela.heading(col, text=txt, anchor=anc)
            self.tabela.column(col, width=w, anchor=anc, stretch=(col == "arquivo"))
        self.tabela.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        botoes = ttk.Frame(p1)
        botoes.grid(row=1, column=1, sticky="n", padx=(8, 0), pady=(4, 0))
        ttk.Button(botoes, text="Adicionar planilhas…", command=self._add_arquivos).pack(fill="x")
        ttk.Button(botoes, text="Adicionar pasta…", command=self._add_pasta).pack(fill="x", pady=4)
        ttk.Button(botoes, text="Remover selecionadas", command=self._remover).pack(fill="x")
        ttk.Button(botoes, text="Limpar lista", command=self._limpar).pack(fill="x", pady=(4, 0))
        self.lbl_cobertura = tk.Label(p1, text="", bg=FUNDO, fg=CINZA, justify="left", anchor="w",
                                      font=(fam, 9))
        self.lbl_cobertura.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        p1.bind("<Configure>", lambda e: self.lbl_cobertura.configure(wraplength=e.width - 24))

        # Passo 2 - saída
        p2 = ttk.LabelFrame(raiz, text="2. Escolha onde guardar o arquivo do trimestre",
                            style="Passo.TLabelframe", padding=(10, 4, 10, 8))
        p2.grid(row=4, column=0, sticky="ew", pady=(0, 8))
        p2.columnconfigure(0, weight=1)
        ttk.Label(p2, text="Por padrão, a pasta das planilhas mensais. O arquivo se chama "
                           "Boletim_Trimestral_<N>T_<Ano>.xlsx e é substituído se já existir.",
                  style="Dica.TLabel").grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Entry(p2, textvariable=self.var_saida).grid(row=1, column=0, sticky="ew", pady=(4, 0), ipady=2)
        ttk.Button(p2, text="Escolher pasta…", command=self._escolhe_saida).grid(
            row=1, column=1, padx=(8, 0), pady=(4, 0))

        # Ação
        acao = ttk.Frame(raiz)
        acao.grid(row=5, column=0, sticky="ew", pady=(6, 6))
        acao.columnconfigure(1, weight=1)
        self.btn_gerar = ttk.Button(acao, text="Gerar planilha do trimestre", style="Primario.TButton",
                                    command=self._gerar)
        self.btn_gerar.grid(row=0, column=0, sticky="w")
        self.barra = ttk.Progressbar(acao, mode="indeterminate", length=200)
        self.barra.grid(row=0, column=1, sticky="ew", padx=12)
        self.barra.grid_remove()
        self.btn_abrir_arq = ttk.Button(acao, text="Abrir planilha", command=self._abrir_arquivo,
                                        state="disabled")
        self.btn_abrir_arq.grid(row=0, column=2, sticky="e", padx=(0, 6))
        self.btn_abrir = ttk.Button(acao, text="Abrir pasta de saída", command=self._abrir_pasta,
                                    state="disabled")
        self.btn_abrir.grid(row=0, column=3, sticky="e")

        self.lbl_status = ttk.Label(raiz, text="", style="Dica.TLabel")
        self.lbl_status.grid(row=6, column=0, sticky="w", pady=(0, 4))

        quadro = ttk.LabelFrame(raiz, text="Resultado", style="Passo.TLabelframe", padding=(8, 6))
        quadro.grid(row=7, column=0, sticky="nsew")
        raiz.rowconfigure(7, weight=1)
        quadro.columnconfigure(0, weight=1)
        quadro.rowconfigure(0, weight=1)
        self.txt = tk.Text(quadro, height=9, wrap="word", relief="flat", bg="white",
                           font=(fam, 9), padx=8, pady=6, state="disabled")
        self.txt.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(quadro, command=self.txt.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.tag_configure("titulo", foreground=AZUL, font=(fam, 10, "bold"))
        self.txt.tag_configure("ok", foreground=VERDE, font=(fam, 10, "bold"))
        self.txt.tag_configure("erro", foreground=VERMELHO, font=(fam, 10, "bold"))
        self.txt.tag_configure("aviso", foreground=LARANJA)
        self.txt.tag_configure("destaque", font=(fam, 10, "bold"))

    # ------------------------------------------------------------ planilhas de entrada
    def _pasta_inicial(self) -> str:
        if self.arquivos:
            return str(Path(next(iter(self.arquivos))).parent)
        return str(Path.home())

    def _add_arquivos(self) -> None:
        fs = filedialog.askopenfilenames(
            parent=self, title="Selecione as planilhas mensais (Cadastrados e Finalizados)",
            initialdir=self._pasta_inicial(),
            filetypes=[("Planilhas Excel", "*.xlsx"), ("Todos os arquivos", "*.*")])
        if fs:
            self._incluir([Path(f) for f in fs])

    def _add_pasta(self) -> None:
        d = filedialog.askdirectory(parent=self, title="Pasta com as planilhas mensais",
                                    initialdir=self._pasta_inicial())
        if not d:
            return
        fs = lista_planilhas([Path(d)])
        if not fs:
            messagebox.showinfo(TITULO, "Nenhuma planilha Projetos_Cadastrados_… ou "
                                        "Projetos_Finalizados_… foi encontrada nessa pasta.", parent=self)
            return
        self._incluir(fs)

    def _incluir(self, arquivos: list[Path]) -> None:
        erros = []
        self.configure(cursor="watch")
        self.update_idletasks()
        try:
            for a in arquivos:
                chave = str(a.resolve())
                if chave in self.arquivos:
                    continue
                try:
                    info = le_mensal(a)
                except ValueError as e:
                    erros.append(str(e))
                    continue
                repetido = next((k for k, v in self.arquivos.items()
                                 if v["tipo"] == info["tipo"] and v["periodo"] == info["periodo"]), None)
                if repetido:
                    erros.append(f"Já existe uma planilha de {info['tipo']} de {nome_mes(info['periodo'])} "
                                 f"na lista ({Path(repetido).name}). '{a.name}' não foi incluída.")
                    continue
                self.arquivos[chave] = info
        finally:
            self.configure(cursor="")
        if erros:
            messagebox.showwarning(TITULO, "Algumas planilhas não foram incluídas:\n\n• " +
                                   "\n• ".join(erros), parent=self)
        if self.arquivos and not self.saida_escolhida:
            self.var_saida.set(str(Path(next(iter(self.arquivos))).parent))
        self._atualiza()

    def _remover(self) -> None:
        for item in self.tabela.selection():
            self.arquivos.pop(item, None)
        self._atualiza()

    def _limpar(self) -> None:
        self.arquivos.clear()
        self._atualiza()

    def _escolhe_saida(self) -> None:
        d = filedialog.askdirectory(parent=self, title="Pasta para o arquivo do trimestre",
                                    initialdir=self.var_saida.get() or self._pasta_inicial())
        if d:
            self.saida_escolhida = True
            self.var_saida.set(d)

    def _atualiza(self) -> None:
        self.tabela.delete(*self.tabela.get_children())
        itens = sorted(self.arquivos.items(), key=lambda kv: (kv[1]["periodo"], kv[1]["tipo"]))
        for chave, info in itens:
            self.tabela.insert("", "end", iid=chave, values=(
                nome_mes(info["periodo"]), info["tipo"], len(info["dados"]), info["arquivo"].name))

        n = len(self.arquivos)
        if not n:
            self.lbl_cobertura.configure(text="Nenhuma planilha incluída.", fg=CINZA)
        else:
            trimestres = {(v["periodo"].year, v["periodo"].quarter) for v in self.arquivos.values()}
            if len(trimestres) > 1:
                self.lbl_cobertura.configure(
                    text="As planilhas são de trimestres diferentes. Remova as que não são do trimestre.",
                    fg=VERMELHO)
            else:
                faltam = avisos_cobertura(list(self.arquivos.values()))
                if faltam:
                    self.lbl_cobertura.configure(
                        text=f"{n} de 6 planilhas. " + " ".join(faltam) +
                             " (É possível gerar mesmo assim; o aviso vai para o Resumo.)", fg=LARANJA)
                else:
                    self.lbl_cobertura.configure(text="6 de 6 planilhas – trimestre completo.", fg=VERDE)

        pronto = n > 0 and not self._rodando
        self.btn_gerar.configure(state="normal" if pronto else "disabled")
        if not self._rodando:
            self.lbl_status.configure(text="Tudo pronto. Clique em “Gerar planilha do trimestre”."
                                      if pronto else "Inclua as planilhas mensais para começar.")

    # ------------------------------------------------------------ execução
    def _gerar(self) -> None:
        arquivos = [v["arquivo"] for v in self.arquivos.values()]
        saida = self.var_saida.get().strip() or None
        self._rodando = True
        self._atualiza()
        self.btn_abrir.configure(state="disabled")
        self.btn_abrir_arq.configure(state="disabled")
        self.barra.grid()
        self.barra.start(12)
        self.lbl_status.configure(text="Processando…")
        self._escreve([("Processando…\n", None)])

        def trabalho():
            try:
                r = processar(arquivos, saida)
                self.after(0, self._concluido, r, None)
            except Exception as e:
                self.after(0, self._concluido, None, e)

        threading.Thread(target=trabalho, daemon=True).start()

    def _concluido(self, r: dict | None, erro: Exception | None) -> None:
        self._rodando = False
        self.barra.stop()
        self.barra.grid_remove()
        self._atualiza()
        if erro:
            self.lbl_status.configure(text="Não foi possível gerar a planilha do trimestre.")
            self._escreve([("Erro\n", "erro"), (f"{erro}\n", None)])
            messagebox.showerror(TITULO, str(erro), parent=self)
            return

        self.ultimo_arquivo = r["arquivo"]
        self.btn_abrir.configure(state="normal")
        self.btn_abrir_arq.configure(state="normal")
        self.lbl_status.configure(text=f"Concluído – {r['trimestre']}.")
        c, f = r["cadastrados"], r["finalizados"]
        partes = [(f"Concluído – {r['trimestre']}\n\n", "ok"),
                  (f"Projetos cadastrados: {c['Qtd']}   |   Investimento previsto: {moeda(c['Custo'])}\n",
                   "destaque"),
                  (f"Projetos finalizados: {f['Qtd']}   |   Custo total: {moeda(f['Custo'])}   |   "
                   f"Custo agregado: {moeda(f['R$/MWh'])}/MWh\n", "destaque"),
                  (f"Pendências em aberto: {r['pendencias']} (resolvidas no trimestre: "
                   f"{r['pendencias_resolvidas']})\n", "destaque"),
                  (f"Duplicidades removidas: {r['duplicidades']}\n", None),
                  ("\nPor mês\n", "titulo")]
        for mes, (nc, nf) in r["por_mes"].items():
            partes.append((f"   {mes}: {nc} cadastrados, {nf} finalizados\n", None))
        if r["avisos"]:
            partes.append(("\nAtenção\n", "titulo"))
            for a in r["avisos"]:
                partes.append((f"   • {a}\n", "aviso"))
        partes += [("\nArquivo gerado\n", "titulo"), (f"   {r['arquivo']}\n", None)]
        self._escreve(partes)

    def _escreve(self, partes) -> None:
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        for texto, tag in partes:
            self.txt.insert("end", texto, tag or ())
        self.txt.configure(state="disabled")

    def _abre(self, alvo: Path) -> None:
        try:
            if sys.platform.startswith("win"):
                os.startfile(alvo)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(alvo)])
            else:
                subprocess.Popen(["xdg-open", str(alvo)])
        except Exception as e:
            messagebox.showerror(TITULO, f"Não foi possível abrir:\n{e}", parent=self)

    def _abrir_pasta(self) -> None:
        if self.ultimo_arquivo:
            self._abre(self.ultimo_arquivo.parent)

    def _abrir_arquivo(self) -> None:
        if self.ultimo_arquivo:
            self._abre(self.ultimo_arquivo)


def moeda(v) -> str:
    if v is None:
        return "–"
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def abrir_interface() -> None:
    app = InterfaceTrimestre()
    app.geometry("920x900")
    app.mainloop()


if __name__ == "__main__":
    abrir_interface()
