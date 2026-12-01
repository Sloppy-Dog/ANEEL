# -*- coding: utf-8 -*-
"""
Interface gráfica - Projetos Avaliados pela ANEEL (Notas Técnicas × Despachos).

Explica o que o programa faz e guia o usuário em três passos:
  1. escolher a pasta com as Notas Técnicas (PDF);
  2. escolher a pasta com os Despachos (PDF);
  3. escolher a pasta onde a planilha será gravada.

O processamento é feito por Coleta_Projetos_Avaliados.processar().

Uso:
    python Interface_Avaliados.py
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
from Coleta_Projetos_Avaliados import (  # noqa: E402
    ARQ_EQUIVALENCIAS, ErroDeEntrada, SemDespachos, carregar_equivalencias, fmt_real, processar)

TITULO = "Projetos Avaliados – Notas Técnicas e Despachos"

EXPLICACAO = (
    "Este programa lê os PDFs de duas pastas e monta a planilha Projetos_Avaliados_<Mês>_<Ano>.xlsx:\n"
    "   •  Notas Técnicas – do nome do arquivo e do texto tira o nº da NT, o processo, o nº SEI, o analista "
    "e o mês da última assinatura; de cada projeto tira código, distribuidora, tipologia, energia, demanda, "
    "RCB, parecer e valor aprovado. NTs de revisão (manifestação) vão para a aba Revisões e as de projeto "
    "piloto (avaliação inicial, com valor previsto) para a aba Pilotos.\n"
    "   •  Despachos – lê número, data, processo, proponente e valor reconhecido de cada projeto e confere "
    "com a NT do mesmo código de projeto: valor, código e distribuidora. O que não bater aparece na aba "
    "Divergências e fica destacado em vermelho. Projeto aprovado parcialmente ou reprovado recebe o "
    "conceito final da NT no campo Despacho (o Despacho só sai depois da NT de revisão).\n"
    "Os nomes padronizados de distribuidoras e tipologias ficam no arquivo Equivalencias_Avaliados.xlsx, "
    "que você pode editar quando uma distribuidora mudar de nome."
)

AZUL = "#123B66"
AZUL_CLARO = "#E8EEF5"
CINZA = "#5B6573"
VERDE = "#1E7B3A"
VERMELHO = "#B3261E"
LARANJA = "#9A5B00"
FUNDO = "#F7F9FB"


class InterfaceAvaliados(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(TITULO)
        self.configure(bg=FUNDO)
        self.minsize(820, 760)

        self.var_nt = tk.StringVar()
        self.var_desp = tk.StringVar()
        self.var_saida = tk.StringVar()
        self.saida_escolhida = False
        self.ultimo_arquivo: Path | None = None
        self._rodando = False

        self._estilos()
        self._monta_tela()
        for v in (self.var_nt, self.var_desp, self.var_saida):
            v.trace_add("write", lambda *_: self._atualiza_botao())
        self._atualiza_botao()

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
        st.configure("Horizontal.TProgressbar", troughcolor=AZUL_CLARO, background=AZUL)

    def _monta_tela(self) -> None:
        raiz = ttk.Frame(self, padding=(20, 16, 20, 16))
        raiz.pack(fill="both", expand=True)
        raiz.columnconfigure(0, weight=1)

        ttk.Label(raiz, text=TITULO, style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(raiz, text="Programa de Eficiência Energética – projetos avaliados no mês",
                  style="Sub.TLabel").grid(row=1, column=0, sticky="w", pady=(0, 10))

        caixa = tk.Frame(raiz, bg=AZUL_CLARO, highlightthickness=0)
        caixa.grid(row=2, column=0, sticky="ew", pady=(0, 12))
        tk.Label(caixa, text="O que este programa faz", bg=AZUL_CLARO, fg=AZUL,
                 font=(self._fam(), 10, "bold")).pack(anchor="w", padx=12, pady=(8, 2))
        self.lbl_explica = tk.Label(caixa, text=EXPLICACAO, bg=AZUL_CLARO, fg="#1F2933",
                                    justify="left", anchor="w", font=(self._fam(), 9))
        self.lbl_explica.pack(fill="x", padx=12, pady=(0, 10))
        caixa.bind("<Configure>", lambda e: self.lbl_explica.configure(wraplength=e.width - 28))

        self._passo(raiz, 3, "1. Escolha a pasta das Notas Técnicas",
                    "PDFs das NTs do mês (avaliação final, revisão e piloto). Subpastas também são lidas.",
                    self.var_nt, self._escolhe_nt)
        self._passo(raiz, 4, "2. Escolha a pasta dos Despachos",
                    "PDFs dos Despachos. Cada Despacho é ligado à NT que tem o mesmo código de projeto.",
                    self.var_desp, self._escolhe_desp)
        self._passo(raiz, 5, "3. Escolha onde guardar a planilha",
                    "Por padrão, a pasta acima da pasta das NTs. Arquivo com o mesmo nome é substituído.",
                    self.var_saida, self._escolhe_saida)

        acao = ttk.Frame(raiz)
        acao.grid(row=6, column=0, sticky="ew", pady=(6, 6))
        acao.columnconfigure(1, weight=1)
        self.btn_gerar = ttk.Button(acao, text="Gerar planilha", style="Primario.TButton",
                                    command=self._gerar)
        self.btn_gerar.grid(row=0, column=0, sticky="w")
        self.barra = ttk.Progressbar(acao, mode="determinate", length=200)
        self.barra.grid(row=0, column=1, sticky="ew", padx=12)
        self.barra.grid_remove()
        ttk.Button(acao, text="Editar equivalências", command=self._abrir_equivalencias).grid(
            row=0, column=2, sticky="e", padx=(0, 8))
        self.btn_abrir = ttk.Button(acao, text="Abrir planilha", command=self._abrir_planilha,
                                    state="disabled")
        self.btn_abrir.grid(row=0, column=3, sticky="e")

        self.lbl_status = ttk.Label(raiz, text="Preencha os passos 1 e 2 para começar.",
                                    style="Dica.TLabel")
        self.lbl_status.grid(row=7, column=0, sticky="w", pady=(0, 4))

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
        f = self._fam()
        self.txt.tag_configure("titulo", foreground=AZUL, font=(f, 10, "bold"))
        self.txt.tag_configure("ok", foreground=VERDE, font=(f, 10, "bold"))
        self.txt.tag_configure("erro", foreground=VERMELHO, font=(f, 10, "bold"))
        self.txt.tag_configure("alerta", foreground=LARANJA)
        self.txt.tag_configure("destaque", font=(f, 10, "bold"))

    def _passo(self, pai, linha, titulo, dica, var, comando) -> None:
        f = ttk.LabelFrame(pai, text=titulo, style="Passo.TLabelframe", padding=(10, 4, 10, 8))
        f.grid(row=linha, column=0, sticky="ew", pady=(0, 8))
        f.columnconfigure(0, weight=1)
        ttk.Label(f, text=dica, style="Dica.TLabel").grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Entry(f, textvariable=var).grid(row=1, column=0, sticky="ew", pady=(4, 0), ipady=2)
        ttk.Button(f, text="Escolher pasta…", command=comando).grid(row=1, column=1, padx=(8, 0), pady=(4, 0))

    # ------------------------------------------------------------ escolhas
    def _pasta_inicial(self) -> str:
        for v in (self.var_nt, self.var_desp):
            if v.get().strip():
                return str(Path(v.get().strip()).parent)
        return str(Path.home())

    def _escolhe_pasta(self, titulo: str, atual: str = "") -> str:
        return filedialog.askdirectory(parent=self, title=titulo,
                                       initialdir=atual or self._pasta_inicial())

    def _escolhe_nt(self) -> None:
        d = self._escolhe_pasta("Pasta das NOTAS TÉCNICAS", self.var_nt.get())
        if d:
            self.var_nt.set(d)
            if not self.saida_escolhida:
                self.var_saida.set(str(Path(d).parent))

    def _escolhe_desp(self) -> None:
        d = self._escolhe_pasta("Pasta dos DESPACHOS", self.var_desp.get())
        if d:
            self.var_desp.set(d)

    def _escolhe_saida(self) -> None:
        d = self._escolhe_pasta("Pasta para a planilha de saída", self.var_saida.get())
        if d:
            self.saida_escolhida = True
            self.var_saida.set(d)

    def _atualiza_botao(self) -> None:
        pronto = bool(self.var_nt.get().strip() and self.var_desp.get().strip())
        self.btn_gerar.configure(state="normal" if pronto and not self._rodando else "disabled")
        if pronto and not self._rodando:
            self.lbl_status.configure(text="Tudo pronto. Clique em “Gerar planilha”.")

    # ------------------------------------------------------------ execução
    def _gerar(self, permitir_sem_despachos: bool = False) -> None:
        nt = Path(self.var_nt.get().strip())
        desp = Path(self.var_desp.get().strip())
        saida = self.var_saida.get().strip()
        saida = Path(saida) if saida else nt.parent
        self._ultimo_pedido = permitir_sem_despachos

        self._rodando = True
        self.btn_gerar.configure(state="disabled")
        self.btn_abrir.configure(state="disabled")
        self.barra.configure(value=0, maximum=1)
        self.barra.grid()
        self.lbl_status.configure(text="Lendo os PDFs…")
        self._escreve([("Processando…\n", None)])

        def progresso(i, n, nome):
            self.after(0, self._progresso, i, n, nome)

        def trabalho():
            try:
                r = processar(nt, desp, saida, progresso=progresso,
                              permitir_sem_despachos=permitir_sem_despachos)
                self.after(0, self._concluido, r, None)
            except Exception as e:
                self.after(0, self._concluido, None, e)

        threading.Thread(target=trabalho, daemon=True).start()

    def _progresso(self, i: int, n: int, nome: str) -> None:
        self.barra.configure(maximum=n, value=i)
        acao = "Verificando" if nome.startswith("verificando ") else "Lendo"
        self.lbl_status.configure(text=f"{acao} {i} de {n}: {nome.removeprefix('verificando ')[:80]}")

    def _concluido(self, r: dict | None, erro: Exception | None) -> None:
        self._rodando = False
        self.barra.grid_remove()
        self._atualiza_botao()
        if isinstance(erro, SemDespachos):
            self._escreve([("Atenção\n", "alerta"), (f"{erro}\n", None)])
            if messagebox.askyesno(TITULO, f"{erro}\n\nDeseja gerar a planilha mesmo assim?",
                                   icon="warning", parent=self):
                self._gerar(permitir_sem_despachos=True)
            else:
                self.lbl_status.configure(text="Escolha a pasta de Despachos e clique em “Gerar planilha”.")
            return
        if erro:
            self.lbl_status.configure(text="Não foi possível gerar a planilha.")
            if isinstance(erro, ErroDeEntrada):  # pasta ou arquivo errado: explicação para o usuário
                self._escreve([("Verifique as pastas escolhidas\n", "erro"), (f"{erro}\n", None)])
                messagebox.showwarning(TITULO, str(erro), parent=self)
            else:  # erro inesperado
                self._escreve([("Erro inesperado\n", "erro"), (f"{type(erro).__name__}: {erro}\n", None)])
                messagebox.showerror(TITULO, f"Erro inesperado:\n{type(erro).__name__}: {erro}", parent=self)
            return

        self.ultimo_arquivo = r["arquivo"]
        self.btn_abrir.configure(state="normal")
        self.lbl_status.configure(text=f"Concluído – {r['periodo']}.")
        divs = r["divergencias"]
        partes = [
            (f"Concluído – {r['periodo']}\n\n", "ok"),
            (f"Avaliações: {r['avaliacoes']} NTs, {r['projetos']} projetos, "
             f"R$ {fmt_real(r['valor'])}\n", "destaque"),
            (f"Revisões: {r['revisoes']}    Pilotos: {r['pilotos']}    Outros: {r['outros']}    "
             f"Despachos lidos: {r['despachos']}\n",
             "destaque"),
            (f"Divergências NT × Despacho: {len(divs)}\n", "erro" if divs else "ok"),
        ]
        for x in divs:
            cod = x.codigo if "," not in x.codigo else f"({x.codigo.count(',') + 1} projetos)"
            partes.append((f"   • {x.tipo} – {x.documento} {cod}: {x.descricao}\n", None))
        if r["avisos"] or r["erros"] or r["tipologias_nao_reconhecidas"]:
            partes.append(("\nPontos para conferir (aba Controle)\n", "titulo"))
            for doc, a in r["avisos"]:
                partes.append((f"   • {doc}: {a}\n", "alerta"))
            for e in r["erros"]:
                partes.append((f"   • {e[0]}: {e[-1]}\n", "erro" if e[2] == "Erro" else "alerta"))
            for t in r["tipologias_nao_reconhecidas"]:
                partes.append((f"   • Tipologia não reconhecida: \"{t}\"\n", "alerta"))
        partes.append(("\nArquivo gerado\n", "titulo"))
        partes.append((f"   {r['arquivo']}\n", None))
        self._escreve(partes)

    def _escreve(self, partes) -> None:
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        for texto, tag in partes:
            self.txt.insert("end", texto, tag or ())
        self.txt.configure(state="disabled")

    def _abrir(self, alvo: Path) -> None:
        try:
            if sys.platform.startswith("win"):
                os.startfile(alvo)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(alvo)])
            else:
                subprocess.Popen(["xdg-open", str(alvo)])
        except Exception as e:
            messagebox.showerror(TITULO, f"Não foi possível abrir:\n{e}", parent=self)

    def _abrir_planilha(self) -> None:
        if self.ultimo_arquivo:
            self._abrir(self.ultimo_arquivo)

    def _abrir_equivalencias(self) -> None:
        try:
            carregar_equivalencias()  # cria o arquivo com os valores iniciais, se não existir
        except Exception as e:
            messagebox.showerror(TITULO, f"Não foi possível ler {ARQ_EQUIVALENCIAS.name}:\n{e}", parent=self)
            return
        self._abrir(ARQ_EQUIVALENCIAS)


def abrir_interface() -> None:
    app = InterfaceAvaliados()
    app.geometry("900x900")
    app.mainloop()


if __name__ == "__main__":
    abrir_interface()
