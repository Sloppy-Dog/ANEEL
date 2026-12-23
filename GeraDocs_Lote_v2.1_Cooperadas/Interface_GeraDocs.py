# -*- coding: utf-8 -*-
"""
Interface gráfica - GeraDocs Lote v2.1 - Cooperadas.

Guia o usuário em três passos:
  1. escolher a entrada: uma pasta com arquivos JSON ou arquivos específicos;
  2. escolher a pasta de saída, onde os documentos serão gravados;
  3. informar o avaliador (opcional) e gerar os arquivos em Word.

Os documentos são gerados por GeraDocs_Lote_v2.1_Cooperadas.gerar_todos().

Uso:
    python Interface_GeraDocs.py
"""
from __future__ import annotations

import importlib.util
import logging
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from dataclasses import dataclass, field
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, List, Optional

PASTA = Path(__file__).resolve().parent
PROGRAMA = PASTA / "GeraDocs_Lote_v2.1_Cooperadas.py"
TITULO = "GeraDocs Lote v2.1 – Cooperadas"
PASTA_SAIDA_PADRAO = "Documentos Word"

EXPLICACAO = (
    "Gera a Nota Técnica, o Ofício e o Despacho em Word a partir de arquivos JSON de projetos "
    "aprovados e sem glosa. Aceita projetos cooperados (uma proponente e uma ou mais cooperadas) e "
    "lotes de projetos. O tipo de cada arquivo é reconhecido automaticamente."
)

AZUL = "#123B66"
AZUL_CLARO = "#E8EEF5"
CINZA = "#5B6573"
VERDE = "#1E7B3A"
VERMELHO = "#B3261E"
LARANJA = "#9A5B00"
FUNDO = "#F7F9FB"
MARCADO, DESMARCADO = "☑", "☐"


def carregar_programa():
    """Importa o GeraDocs (o nome do arquivo tem pontos e não aceita import comum)."""
    spec = importlib.util.spec_from_file_location("geradocs_cooperadas", PROGRAMA)
    modulo = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = modulo
    spec.loader.exec_module(modulo)
    return modulo


# ---------------------------------------------------------------- processamento
@dataclass
class ItemEntrada:
    """Um arquivo JSON da pasta de entrada, já conferido."""
    caminho: Path
    tipo: str = "–"
    empresa: str = "–"
    avaliador: str = ""
    erro: str = ""


@dataclass
class Resultado:
    item: ItemEntrada
    arquivos: List[Path] = field(default_factory=list)
    avisos: List[str] = field(default_factory=list)
    erro: str = ""


def analisar_json(gd, caminho: Path) -> ItemEntrada:
    """Confere o JSON com as mesmas regras da geração, sem gravar nada."""
    item = ItemEntrada(caminho)
    try:
        dados = gd.carregar_json(caminho)
        item.empresa = gd.display_text(dados.get("sigla")).strip() or "–"
        if gd.eh_projeto_cooperado(dados):
            item.tipo = "Cooperado"
            n = len(gd.preparar_cooperado(dados)["cooperadas"])
            item.tipo = f"Cooperado ({n} cooperada{'s' if n > 1 else ''})"
        else:
            projetos = gd.extrair_projetos(dados)
            item.tipo = f"Lote ({len(projetos)} projeto{'s' if len(projetos) > 1 else ''})"
            gd.validar_lote_aprovado(dados, projetos)
        item.avaliador = gd.detectar_avaliador(dados, caminho)
    except Exception as e:
        item.erro = str(e) or type(e).__name__
    return item


def listar_entrada(gd, pasta: Path) -> List[ItemEntrada]:
    arquivos = sorted((p for p in pasta.iterdir() if p.is_file() and p.suffix.lower() == ".json"),
                      key=lambda p: p.name.lower())
    return [analisar_json(gd, p) for p in arquivos]


def pasta_inicial(pasta: Optional[Path]) -> str:
    return str(pasta if pasta and pasta.is_dir() else Path.home())


def mover_sem_sobrescrever(arquivos: List[Path], destino: Path) -> List[Path]:
    """Move os documentos; se algum nome já existir, numera todos: "nome (2).docx"."""
    destino.mkdir(parents=True, exist_ok=True)
    n = 1
    while True:
        sufixo = f" ({n})" if n > 1 else ""
        alvos = [destino / f"{a.stem}{sufixo}{a.suffix}" for a in arquivos]
        if not any(a.exists() for a in alvos):
            break
        n += 1
    for origem, alvo in zip(arquivos, alvos):
        shutil.move(str(origem), str(alvo))
    return alvos


class ColetorDeAvisos(logging.Handler):
    def __init__(self) -> None:
        super().__init__(level=logging.WARNING)
        self.mensagens: List[str] = []

    def emit(self, record: logging.LogRecord) -> None:
        self.mensagens.append(record.getMessage())


def gerar_documentos(gd, itens: List[ItemEntrada], saida: Path, avaliador: str = "",
                     progresso: Optional[Callable[[int, int, str], None]] = None) -> List[Resultado]:
    """Gera os documentos de cada JSON; o erro de um arquivo não interrompe os demais.

    Com mais de um JSON, cada um ganha uma subpasta com o seu nome, pois projetos
    da mesma empresa produzem documentos de nomes iguais.
    """
    resultados = []
    for i, item in enumerate(itens, start=1):
        if progresso:
            progresso(i, len(itens), item.caminho.name)
        resultado = Resultado(item)
        coletor = ColetorDeAvisos()
        gd.LOGGER.addHandler(coletor)
        try:
            # O nome sempre vai preenchido, para o programa não perguntar no console.
            nome = avaliador.strip() or item.avaliador or gd.AVALIADOR_PADRAO
            destino = saida / item.caminho.stem.strip(" .") if len(itens) > 1 else saida
            with tempfile.TemporaryDirectory() as temporaria:
                gerados = gd.gerar_todos(item.caminho, gd.DEFAULT_TEMPLATES_DIR,
                                         Path(temporaria), nome)
                resultado.arquivos = mover_sem_sobrescrever(list(gerados.values()), destino)
        except Exception as e:
            resultado.erro = str(e) or type(e).__name__
        finally:
            gd.LOGGER.removeHandler(coletor)
        resultado.avisos = coletor.mensagens
        resultados.append(resultado)
    return resultados


# ------------------------------------------------------------------------- tela
class InterfaceGeraDocs(tk.Tk):
    def __init__(self, gd) -> None:
        super().__init__()
        self.gd = gd
        self.title(TITULO)
        self.configure(bg=FUNDO)
        self.minsize(800, 640)

        self.var_entrada = tk.StringVar()
        self.var_saida = tk.StringVar()
        self.var_avaliador = tk.StringVar()
        self.pasta_entrada: Optional[Path] = None
        self.saida_escolhida = False
        self.itens: List[ItemEntrada] = []
        self.marcados: set = set()
        self.pasta_gerada: Optional[Path] = None
        self._rodando = False
        self._fila: queue.Queue = queue.Queue()

        self._estilos()
        self._monta_tela()
        self._atualiza_botao()
        self.protocol("WM_DELETE_WINDOW", self._fechar)

    # ------------------------------------------------------------ aparência
    def _fam(self) -> str:
        return "Segoe UI" if sys.platform.startswith("win") else "TkDefaultFont"

    def _estilos(self) -> None:
        st = ttk.Style(self)
        if "clam" in st.theme_names():
            st.theme_use("clam")
        fam = self._fam()
        st.configure(".", background=FUNDO, font=(fam, 10))
        st.configure("Titulo.TLabel", font=(fam, 15, "bold"), foreground=AZUL)
        st.configure("Dica.TLabel", foreground=CINZA, font=(fam, 9))
        st.configure("Passo.TLabelframe", bordercolor="#C9D3DE")
        st.configure("Passo.TLabelframe.Label", font=(fam, 10, "bold"), foreground=AZUL)
        st.configure("Primario.TButton", font=(fam, 11, "bold"), foreground="white",
                     background=AZUL, padding=(18, 8), borderwidth=0)
        st.map("Primario.TButton",
               background=[("disabled", "#9AA9BA"), ("active", "#0D2C4D")],
               foreground=[("disabled", "#EEF2F6")])
        st.configure("TButton", padding=(10, 4))
        st.configure("Treeview", background="white", fieldbackground="white", rowheight=24)
        st.configure("Treeview.Heading", font=(fam, 9, "bold"), foreground=AZUL)
        st.configure("Horizontal.TProgressbar", troughcolor=AZUL_CLARO, background=AZUL)

    def _monta_tela(self) -> None:
        raiz = ttk.Frame(self, padding=(20, 14, 20, 14))
        raiz.pack(fill="both", expand=True)
        raiz.columnconfigure(0, weight=1)
        raiz.rowconfigure(2, weight=1)
        raiz.rowconfigure(6, weight=1)

        ttk.Label(raiz, text=TITULO, style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        explica = tk.Label(raiz, text=EXPLICACAO, bg=AZUL_CLARO, fg="#1F2933", justify="left",
                           anchor="w", padx=12, pady=8, font=(self._fam(), 9))
        explica.grid(row=1, column=0, sticky="ew", pady=(6, 10))
        explica.bind("<Configure>", lambda e: explica.configure(wraplength=e.width - 28))

        # Passo 1: entrada e lista de arquivos
        p1 = ttk.LabelFrame(raiz, text=" 1. Entrada: pasta ou arquivos JSON ",
                            style="Passo.TLabelframe", padding=10)
        p1.grid(row=2, column=0, sticky="nsew", pady=(0, 8))
        p1.columnconfigure(0, weight=1)
        p1.rowconfigure(1, weight=1)
        ttk.Entry(p1, textvariable=self.var_entrada, state="readonly").grid(
            row=0, column=0, sticky="ew", padx=(0, 8))
        botoes = ttk.Frame(p1)
        botoes.grid(row=0, column=1, columnspan=2)
        self.btn_arquivo = ttk.Button(botoes, text="Escolher arquivo…",
                                      command=self._escolhe_arquivos)
        self.btn_arquivo.pack(side="left", padx=(0, 6))
        self.btn_entrada = ttk.Button(botoes, text="Escolher pasta…", command=self._escolhe_entrada)
        self.btn_entrada.pack(side="left")
        colunas = (("gerar", "Gerar", 50), ("arquivo", "Arquivo", 230), ("tipo", "Tipo", 195),
                   ("empresa", "Empresa", 130), ("situacao", "Situação", 150))
        self.tabela = ttk.Treeview(p1, columns=[c[0] for c in colunas], show="headings",
                                   height=5, selectmode="browse")
        for chave, texto, largura in colunas:
            self.tabela.heading(chave, text=texto, anchor="center" if chave == "gerar" else "w")
            self.tabela.column(chave, width=largura, minwidth=50, stretch=chave == "arquivo",
                               anchor="center" if chave == "gerar" else "w")
        self.tabela.tag_configure("erro", foreground=VERMELHO)
        self.tabela.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=(8, 4))
        barra = ttk.Scrollbar(p1, orient="vertical", command=self.tabela.yview)
        barra.grid(row=1, column=2, sticky="ns", pady=(8, 4))
        self.tabela.configure(yscrollcommand=barra.set)
        self.tabela.bind("<Button-1>", self._clique_tabela)
        self.tabela.bind("<space>", lambda _: self._alterna(self.tabela.focus()))
        self.tabela.bind("<<TreeviewSelect>>", self._mostra_problema)
        self.lbl_lista = ttk.Label(p1, text="Escolha um arquivo JSON, ou a pasta para ver todos.",
                                   style="Dica.TLabel")
        self.lbl_lista.grid(row=2, column=0, columnspan=3, sticky="w")

        # Passo 2: saída
        p2 = ttk.LabelFrame(raiz, text=" 2. Pasta de saída (documentos Word) ",
                            style="Passo.TLabelframe", padding=10)
        p2.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        p2.columnconfigure(0, weight=1)
        ttk.Entry(p2, textvariable=self.var_saida, state="readonly").grid(
            row=0, column=0, sticky="ew", padx=(0, 8))
        self.btn_saida = ttk.Button(p2, text="Escolher pasta…", command=self._escolhe_saida)
        self.btn_saida.grid(row=0, column=1)

        # Passo 3: avaliador e geração
        p3 = ttk.LabelFrame(raiz, text=" 3. Avaliador e geração ",
                            style="Passo.TLabelframe", padding=10)
        p3.grid(row=4, column=0, sticky="ew", pady=(0, 8))
        p3.columnconfigure(2, weight=1)
        ttk.Label(p3, text="Avaliador:").grid(row=0, column=0, padx=(0, 6))
        self.cmb_avaliador = ttk.Combobox(p3, textvariable=self.var_avaliador, width=20,
                                          values=list(self.gd.AVALIADORES_CONHECIDOS))
        self.cmb_avaliador.grid(row=0, column=1)
        ttk.Label(p3, text="Aparece no nome dos arquivos. Em branco, usa o nome indicado no JSON.",
                  style="Dica.TLabel").grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 0))
        self.btn_gerar = ttk.Button(p3, text="Gerar documentos", style="Primario.TButton",
                                    command=self._gerar)
        self.btn_gerar.grid(row=0, column=3, rowspan=2)

        andamento = ttk.Frame(raiz)
        andamento.grid(row=5, column=0, sticky="ew", pady=(0, 6))
        andamento.columnconfigure(1, weight=1)
        self.barra = ttk.Progressbar(andamento, length=180, mode="determinate")
        self.barra.grid(row=0, column=0, padx=(0, 10))
        self.lbl_status = ttk.Label(andamento, text="", style="Dica.TLabel")
        self.lbl_status.grid(row=0, column=1, sticky="w")
        self.btn_abrir = ttk.Button(andamento, text="Abrir pasta de saída", state="disabled",
                                    command=self._abrir_saida)
        self.btn_abrir.grid(row=0, column=2)

        quadro = ttk.Frame(raiz)
        quadro.grid(row=6, column=0, sticky="nsew")
        quadro.columnconfigure(0, weight=1)
        quadro.rowconfigure(0, weight=1)
        self.txt = tk.Text(quadro, height=8, wrap="word", state="disabled", bg="white",
                           relief="solid", borderwidth=1, padx=10, pady=8, font=(self._fam(), 9))
        self.txt.grid(row=0, column=0, sticky="nsew")
        rolagem = ttk.Scrollbar(quadro, orient="vertical", command=self.txt.yview)
        rolagem.grid(row=0, column=1, sticky="ns")
        self.txt.configure(yscrollcommand=rolagem.set)
        for tag, cor in (("ok", VERDE), ("erro", VERMELHO), ("alerta", LARANJA)):
            self.txt.tag_configure(tag, foreground=cor)
        self.txt.tag_configure("titulo", foreground=AZUL, font=(self._fam(), 9, "bold"))

    # --------------------------------------------------------------- escolhas
    def _escolhe_entrada(self) -> None:
        pasta = filedialog.askdirectory(parent=self, title="Pasta com os arquivos JSON",
                                        initialdir=pasta_inicial(self.pasta_entrada))
        if pasta:
            self.definir_entrada(Path(pasta))

    def _escolhe_arquivos(self) -> None:
        nomes = filedialog.askopenfilenames(
            parent=self, title="Arquivo JSON (use Ctrl para escolher mais de um)",
            initialdir=pasta_inicial(self.pasta_entrada),
            filetypes=[("Arquivos JSON", "*.json"), ("Todos os arquivos", "*.*")])
        if nomes:
            self.definir_arquivos([Path(n) for n in nomes])

    def definir_entrada(self, pasta: Path) -> None:
        try:
            itens = listar_entrada(self.gd, pasta)
        except OSError as e:
            messagebox.showerror(TITULO, f"Não foi possível ler a pasta:\n{e}", parent=self)
            return
        self._mostra_itens(itens, pasta, str(pasta))

    def definir_arquivos(self, caminhos: List[Path]) -> None:
        """Usa só os arquivos escolhidos, sem listar o restante da pasta."""
        pasta = caminhos[0].parent
        texto = (str(caminhos[0]) if len(caminhos) == 1
                 else f"{pasta}  ({len(caminhos)} arquivos escolhidos)")
        self._mostra_itens([analisar_json(self.gd, c) for c in caminhos], pasta, texto)

    def _mostra_itens(self, itens: List[ItemEntrada], pasta: Path, texto: str) -> None:
        self.pasta_entrada = pasta
        self.var_entrada.set(texto)
        self.lbl_status.configure(text="")
        self.barra.configure(value=0)
        if not self.saida_escolhida:
            self.var_saida.set(str(pasta / PASTA_SAIDA_PADRAO))
        self.itens = itens
        self.marcados = {i for i, item in enumerate(itens) if not item.erro}
        self.tabela.delete(*self.tabela.get_children())
        for i, item in enumerate(itens):
            self.tabela.insert("", "end", iid=str(i), tags=("erro",) if item.erro else (),
                               values=("–" if item.erro else MARCADO, item.caminho.name, item.tipo,
                                       item.empresa, "Não pode ser gerado" if item.erro else "Pronto"))
        self._resumo_lista()
        self._escreve([])
        problemas = [item for item in itens if item.erro]
        if problemas:
            partes = [("Arquivos que não podem ser gerados\n", "titulo")]
            for item in problemas:
                partes += [(f"{item.caminho.name}\n", "erro"), (f"{item.erro}\n\n", None)]
            self._escreve(partes)
        self._atualiza_botao()

    def _resumo_lista(self) -> None:
        if not self.itens:
            texto = "Nenhum arquivo JSON nesta pasta."
        else:
            texto = (f"{len(self.itens)} arquivo(s) JSON, {len(self.marcados)} marcado(s) para gerar. "
                     "Clique na coluna Gerar para marcar ou desmarcar.")
        self.lbl_lista.configure(text=texto)

    def _clique_tabela(self, evento) -> None:
        if (self.tabela.identify_region(evento.x, evento.y) == "cell"
                and self.tabela.identify_column(evento.x) == "#1"):
            self._alterna(self.tabela.identify_row(evento.y))

    def _alterna(self, linha: str) -> None:
        if self._rodando or not linha or self.itens[int(linha)].erro:
            return
        self.marcados ^= {int(linha)}
        self.tabela.set(linha, "gerar", MARCADO if int(linha) in self.marcados else DESMARCADO)
        self._resumo_lista()
        self._atualiza_botao()

    def _mostra_problema(self, _evento=None) -> None:
        selecao = self.tabela.selection()
        if selecao and not self._rodando and self.itens[int(selecao[0])].erro:
            item = self.itens[int(selecao[0])]
            self._escreve([(f"{item.caminho.name}\n", "erro"), (item.erro, None)])

    def _escolhe_saida(self) -> None:
        pasta = filedialog.askdirectory(parent=self, title="Pasta onde gravar os documentos",
                                        initialdir=pasta_inicial(self.pasta_entrada))
        if pasta:
            self.var_saida.set(str(Path(pasta)))
            self.saida_escolhida = True
            self._atualiza_botao()

    def _atualiza_botao(self) -> None:
        pronto = bool(self.marcados and self.var_saida.get()) and not self._rodando
        self.btn_gerar.configure(state="normal" if pronto else "disabled")
        for botao in (self.btn_arquivo, self.btn_entrada, self.btn_saida):
            botao.configure(state="disabled" if self._rodando else "normal")

    # ---------------------------------------------------------------- geração
    def _gerar(self) -> None:
        itens = [self.itens[i] for i in sorted(self.marcados)]
        avaliador = self.var_avaliador.get().strip()
        sem_nome = [i.caminho.name for i in itens if not (avaliador or i.avaliador)]
        if sem_nome:
            lista = "\n".join(f"  • {n}" for n in sem_nome[:8])
            if len(sem_nome) > 8:
                lista += f"\n  … e mais {len(sem_nome) - 8}"
            if not messagebox.askyesno(
                    TITULO, f"O avaliador não foi informado e não consta nestes arquivos:\n{lista}\n\n"
                            f"Gerar com \"{self.gd.AVALIADOR_PADRAO}\" no nome dos documentos?",
                    parent=self):
                self.cmb_avaliador.focus_set()
                return
        saida = Path(self.var_saida.get())
        self._rodando = True
        self._atualiza_botao()
        self.btn_abrir.configure(state="disabled")
        self.barra.configure(maximum=len(itens), value=0)
        self._escreve([])

        def trabalho() -> None:
            try:
                resultados = gerar_documentos(
                    self.gd, itens, saida, avaliador,
                    lambda i, n, nome: self._fila.put(("progresso", (i, n, nome))))
                self._fila.put(("fim", (resultados, saida)))
            except Exception as e:  # a tela nunca pode ficar presa em "gerando"
                self._fila.put(("falha", e))

        threading.Thread(target=trabalho, daemon=True).start()
        self.after(80, self._le_fila)

    def _le_fila(self) -> None:
        """Atualiza a tela com o andamento (só a thread principal mexe no tkinter)."""
        while True:
            try:
                tipo, valor = self._fila.get_nowait()
            except queue.Empty:
                break
            if tipo == "progresso":
                i, n, nome = valor
                self.barra.configure(value=i - 1)
                self.lbl_status.configure(text=f"Gerando {i} de {n}: {nome}")
                continue
            self._rodando = False
            self._atualiza_botao()
            if tipo == "fim":
                self._concluido(*valor)
            else:
                self.lbl_status.configure(text="Falha na geração.")
                self._escreve([(f"Erro inesperado: {valor}", "erro")])
            return
        self.after(80, self._le_fila)

    def _concluido(self, resultados: List[Resultado], saida: Path) -> None:
        certos = [r for r in resultados if not r.erro]
        falhas = len(resultados) - len(certos)
        self.barra.configure(value=len(resultados))
        documentos = sum(len(r.arquivos) for r in certos)
        resumo = f"Concluído: {documentos} documento(s) de {len(certos)} arquivo(s) JSON."
        if falhas:
            resumo += f" {falhas} com erro."
        self.lbl_status.configure(text=resumo)
        partes = [(resumo + "\n", "erro" if falhas else "ok")]
        for r in resultados:
            partes.append((f"\n{r.item.caminho.name}\n", "titulo"))
            if r.erro:
                partes.append((f"{r.erro}\n", "erro"))
            for aviso in r.avisos:
                partes.append((f"Aviso: {aviso}\n", "alerta"))
            if r.arquivos and r.arquivos[0].parent != saida:
                partes.append((f"Pasta: {r.arquivos[0].parent.name}\n", None))
            for arquivo in r.arquivos:
                partes.append((f"{arquivo.name}\n", None))
        self._escreve(partes)
        if certos:
            self.pasta_gerada = saida
            self.btn_abrir.configure(state="normal")

    def _escreve(self, partes) -> None:
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        for texto, tag in partes:
            self.txt.insert("end", texto, tag or ())
        self.txt.configure(state="disabled")

    def _abrir_saida(self) -> None:
        if not self.pasta_gerada:
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.pasta_gerada)  # type: ignore[attr-defined]
            else:
                abridor = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.Popen([abridor, str(self.pasta_gerada)])
        except OSError as e:
            messagebox.showerror(TITULO, f"Não foi possível abrir a pasta:\n{e}", parent=self)

    def _fechar(self) -> None:
        if self._rodando and not messagebox.askyesno(
                TITULO, "A geração ainda não terminou. Fechar mesmo assim?", parent=self):
            return
        self.destroy()


def abrir_interface() -> int:
    try:
        gd = carregar_programa()
    except ImportError as e:
        janela = tk.Tk()
        janela.withdraw()
        messagebox.showerror(TITULO, f"Falta uma biblioteca: {e.name}\n\n"
                                     "Execute: python -m pip install -r requirements.txt")
        janela.destroy()
        return 1
    app = InterfaceGeraDocs(gd)
    app.geometry("920x720")
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(abrir_interface())
