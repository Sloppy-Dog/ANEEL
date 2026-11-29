import sys
import threading
import customtkinter as ctk

from config import (
    DIR_BAIXADOS,
    DIR_EM_ANALISE,
    DIR_CONCLUIDOS,
    DIR_ERROS,
    ARQUIVO_SENTINELA,
    MAX_PROJETOS_POR_EXECUCAO,
    ONEDRIVE_BASE_DIR,
    inicializar_pastas,
)
from controle_planilha import (
    CAMINHO_PLANILHA_PADRAO,
    listar_grupos_em_branco,
    sincronizar_concluidos_planilha,
    sincronizar_erros_planilha,
)
from main import executar_pools_combinados
from scraper_opee import executar_scraper
from worker_copilot import (
    abortamento_imediato_solicitado,
    recuperar_pastas_com_erro,
    resetar_parada,
    solicitar_parada,
)

# Configuração inicial do CustomTkinter
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")


class _MenuPlanilhaCapturado(Exception):
    """Exceção interna usada apenas para interromper o input() após listar os lotes."""
    pass


class OPEEPipelineApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("OPEE Automation Command Center — Desktop")
        self.geometry("1280x780")
        self.minsize(1100, 700)

        inicializar_pastas()

        # Variáveis de controle de execução
        self.executando = False
        self.fase_atual = "idle"
        self.thread_execucao = None
        self.grupos_planilha: dict[str, list[str]] = {}
        self.lotes_disponiveis: list[tuple[str, str]] = []  # [(valor_input, rotulo_exibicao), ...]
        self.lote_selecionado_var = ctk.StringVar(value="")

        # Configuração do Grid Principal (2 colunas: Controles e Terminal/Logs)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # ----------------------------------------------------------------------
        # PAINEL LATERAL ESQUERDO (Controles, Modos e Parâmetros)
        # ----------------------------------------------------------------------
        self.sidebar = ctk.CTkScrollableFrame(self, width=390, corner_radius=0, fg_color=("#111827", "#0b0f19"))
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_columnconfigure(0, weight=1)

        # Cabeçalho da Sidebar
        self.logo_label = ctk.CTkLabel(
            self.sidebar, text="⚡ OPEE Automation", font=ctk.CTkFont(size=18, weight="bold")
        )
        self.logo_label.grid(row=0, column=0, padx=20, pady=(24, 15), sticky="w")

        # 1. Modo de Extração
        self.lbl_modo = ctk.CTkLabel(
            self.sidebar, text="Modo de Coleta / Execução",
            font=ctk.CTkFont(size=12, weight="bold"), text_color="#9ca3af"
        )
        self.lbl_modo.grid(row=1, column=0, padx=20, pady=(10, 5), sticky="w")

        self.modo_var = ctk.StringVar(value="busca")
        self.frame_modos = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frame_modos.grid(row=2, column=0, padx=20, pady=5, sticky="ew")
        self.frame_modos.grid_columnconfigure((0, 1, 2), weight=1)

        self.btn_m_busca = ctk.CTkButton(
            self.frame_modos, text="Busca/Auto", command=lambda: self.mudar_modo("busca"),
            height=32, font=ctk.CTkFont(size=11)
        )
        self.btn_m_busca.grid(row=0, column=0, padx=2, sticky="ew")

        self.btn_m_planilha = ctk.CTkButton(
            self.frame_modos, text="Planilha", command=lambda: self.mudar_modo("planilha"),
            height=32, font=ctk.CTkFont(size=11), fg_color="#1f2937"
        )
        self.btn_m_planilha.grid(row=0, column=1, padx=2, sticky="ew")

        self.btn_m_offline = ctk.CTkButton(
            self.frame_modos, text="Offline", command=lambda: self.mudar_modo("offline"),
            height=32, font=ctk.CTkFont(size=11), fg_color="#1f2937"
        )
        self.btn_m_offline.grid(row=0, column=2, padx=2, sticky="ew")

        # Área Dinâmica: Busca/Auto OU Seletor de Lotes da Planilha
        self.frame_dinamico = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frame_dinamico.grid(row=3, column=0, padx=20, pady=(10, 5), sticky="ew")
        self.frame_dinamico.grid_columnconfigure(0, weight=1)

        # -- Subframe Busca/Auto --
        self.frame_busca = ctk.CTkFrame(self.frame_dinamico, fg_color="transparent")
        self.frame_busca.grid_columnconfigure(0, weight=1)
        self.lbl_termo = ctk.CTkLabel(
            self.frame_busca, text="Termo / Código de Projeto (Opcional)",
            font=ctk.CTkFont(size=11), text_color="#9ca3af"
        )
        self.lbl_termo.grid(row=0, column=0, pady=(0, 2), sticky="w")
        self.entry_termo = ctk.CTkEntry(
            self.frame_busca, placeholder_text="Ex: PE-00404 (vazio = automático)", height=35
        )
        self.entry_termo.grid(row=1, column=0, sticky="ew")

        # -- Subframe Planilha (Lista de Agrupamentos em Branco) --
        self.frame_planilha = ctk.CTkFrame(self.frame_dinamico, fg_color="#1f2937", corner_radius=10)
        self.frame_planilha.grid_columnconfigure(0, weight=1)

        header_pl = ctk.CTkFrame(self.frame_planilha, fg_color="transparent")
        header_pl.grid(row=0, column=0, padx=10, pady=(8, 4), sticky="ew")
        header_pl.grid_columnconfigure(0, weight=1)

        self.lbl_lotes = ctk.CTkLabel(
            header_pl, text="Lotes Disponíveis (Em Branco)",
            font=ctk.CTkFont(size=11, weight="bold"), text_color="#e5e7eb"
        )
        self.lbl_lotes.grid(row=0, column=0, sticky="w")

        self.btn_recarregar_lotes = ctk.CTkButton(
            header_pl, text="🔄 Recarregar", command=self.carregar_lotes_planilha,
            width=85, height=24, font=ctk.CTkFont(size=10), fg_color="#374151", hover_color="#4b5563"
        )
        self.btn_recarregar_lotes.grid(row=0, column=1, sticky="e")

        self.scroll_lotes = ctk.CTkScrollableFrame(self.frame_planilha, height=130, fg_color="#111827")
        self.scroll_lotes.grid(row=1, column=0, padx=10, pady=(2, 8), sticky="ew")
        self.scroll_lotes.grid_columnconfigure(0, weight=1)

        self.lbl_lote_ativo = ctk.CTkLabel(
            self.frame_planilha, text="Nenhum lote selecionado",
            font=ctk.CTkFont(size=11), text_color="#fbbf24"
        )
        self.lbl_lote_ativo.grid(row=2, column=0, padx=10, pady=(0, 8), sticky="w")

        # Exibe Busca por padrão
        self.frame_busca.grid(row=0, column=0, sticky="ew")

        # 2. Parâmetros & Agentes IA
        self.lbl_params = ctk.CTkLabel(
            self.sidebar, text="Parâmetros e Pool de Agentes",
            font=ctk.CTkFont(size=12, weight="bold"), text_color="#9ca3af"
        )
        self.lbl_params.grid(row=5, column=0, padx=20, pady=(12, 5), sticky="w")

        self.frame_params = ctk.CTkFrame(self.sidebar, fg_color="#1f2937", corner_radius=10)
        self.frame_params.grid(row=6, column=0, padx=20, pady=5, sticky="ew")
        self.frame_params.grid_columnconfigure((0, 1), weight=1)

        # Quantidade de Projetos
        self.lbl_qtd = ctk.CTkLabel(self.frame_params, text="Qtd. Projetos:", font=ctk.CTkFont(size=11))
        self.lbl_qtd.grid(row=0, column=0, padx=12, pady=10, sticky="w")
        self.entry_qtd = ctk.CTkEntry(self.frame_params, width=70, height=28)
        self.entry_qtd.insert(0, str(MAX_PROJETOS_POR_EXECUCAO))
        self.entry_qtd.grid(row=0, column=1, padx=12, pady=10, sticky="e")

        # Slider Copilot
        self.lbl_copilot = ctk.CTkLabel(self.frame_params, text="Agentes Copilot:", font=ctk.CTkFont(size=11))
        self.lbl_copilot.grid(row=1, column=0, padx=12, pady=5, sticky="w")
        self.slider_copilot = ctk.CTkSlider(
            self.frame_params, from_=0, to=5, number_of_steps=5, width=110,
            command=self.atualizar_label_copilot
        )
        self.slider_copilot.set(1)
        self.slider_copilot.grid(row=1, column=1, padx=12, pady=5, sticky="e")
        self.lbl_val_copilot = ctk.CTkLabel(
            self.frame_params, text="1", font=ctk.CTkFont(size=11, weight="bold"), text_color="#3b82f6"
        )
        self.lbl_val_copilot.grid(row=2, column=1, padx=12, pady=(0, 5), sticky="e")

        # Slider ChatGPT
        self.lbl_gpt = ctk.CTkLabel(self.frame_params, text="Agentes ChatGPT:", font=ctk.CTkFont(size=11))
        self.lbl_gpt.grid(row=3, column=0, padx=12, pady=5, sticky="w")
        self.slider_gpt = ctk.CTkSlider(
            self.frame_params, from_=0, to=5, number_of_steps=5, width=110,
            command=self.atualizar_label_gpt
        )
        self.slider_gpt.set(0)
        self.slider_gpt.grid(row=3, column=1, padx=12, pady=5, sticky="e")
        self.lbl_val_gpt = ctk.CTkLabel(
            self.frame_params, text="0", font=ctk.CTkFont(size=11, weight="bold"), text_color="#a855f7"
        )
        self.lbl_val_gpt.grid(row=4, column=1, padx=12, pady=(0, 10), sticky="e")

        # 3. Botões de Ação da Execução
        self.frame_acoes = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frame_acoes.grid(row=7, column=0, padx=20, pady=20, sticky="ew")
        self.frame_acoes.grid_columnconfigure((0, 1), weight=1)

        self.btn_iniciar = ctk.CTkButton(
            self.frame_acoes, text="▶ Iniciar Pipeline", command=self.iniciar_pipeline,
            fg_color="#2563eb", hover_color="#1d4ed8", height=40, font=ctk.CTkFont(size=12, weight="bold")
        )
        self.btn_iniciar.grid(row=0, column=0, columnspan=2, pady=(0, 8), sticky="ew")

        self.btn_recuperar = ctk.CTkButton(
            self.frame_acoes, text="🔄 Recuperar Erros (-r)", command=self.recuperar_erros,
            fg_color="#374151", hover_color="#4b5563", height=35, font=ctk.CTkFont(size=11)
        )
        self.btn_recuperar.grid(row=1, column=0, padx=(0, 4), sticky="ew")

        self.btn_parar = ctk.CTkButton(
            self.frame_acoes, text="⏹ Parar", command=self.parar_pipeline,
            fg_color="#7f1d1d", hover_color="#991b1b", height=35, font=ctk.CTkFont(size=11), state="disabled"
        )
        self.btn_parar.grid(row=1, column=1, padx=(4, 0), sticky="ew")

        # ----------------------------------------------------------------------
        # PAINEL PRINCIPAL DIREITO (Métricas & Console de Logs em Tempo Real)
        # ----------------------------------------------------------------------
        self.main_panel = ctk.CTkFrame(self, corner_radius=0, fg_color=("#0f172a", "#030712"))
        self.main_panel.grid(row=0, column=1, sticky="nsew")
        self.main_panel.grid_rowconfigure(2, weight=1)
        self.main_panel.grid_columnconfigure(0, weight=1)

        # Cabeçalho do Painel
        self.header_frame = ctk.CTkFrame(self.main_panel, fg_color="transparent", height=60)
        self.header_frame.grid(row=0, column=0, padx=25, pady=(20, 10), sticky="ew")
        self.header_frame.grid_columnconfigure(1, weight=1)

        self.lbl_title = ctk.CTkLabel(
            self.header_frame, text="Painel de Execução & Logs em Tempo Real",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        self.lbl_title.grid(row=0, column=0, sticky="w")

        self.lbl_cdp_status = ctk.CTkLabel(
            self.header_frame, text="● CDP: localhost:9222",
            font=ctk.CTkFont(size=11), text_color="#10b981"
        )
        self.lbl_cdp_status.grid(row=0, column=1, sticky="e")

        # Cards de Métricas em Tempo Real
        self.metrics_frame = ctk.CTkFrame(self.main_panel, fg_color="transparent")
        self.metrics_frame.grid(row=1, column=0, padx=25, pady=5, sticky="ew")
        self.metrics_frame.grid_columnconfigure((0, 1, 2, 3), weight=1)

        self.card_baixados = self.criar_card_metrica(self.metrics_frame, "Baixados OPEE", "0", 0)
        self.card_copilot = self.criar_card_metrica(self.metrics_frame, "Analisados Copilot", "0", 1)
        self.card_gpt = self.criar_card_metrica(self.metrics_frame, "Analisados ChatGPT", "0", 2)
        self.card_erros = self.criar_card_metrica(self.metrics_frame, "Erros / Falhas", "0", 3)

        # Terminal / Console de Texto
        self.console_frame = ctk.CTkFrame(
            self.main_panel, fg_color="#090d16", corner_radius=12, border_width=1, border_color="#1f2937"
        )
        self.console_frame.grid(row=2, column=0, padx=25, pady=(15, 25), sticky="nsew")
        self.console_frame.grid_rowconfigure(1, weight=1)
        self.console_frame.grid_columnconfigure(0, weight=1)

        self.console_header = ctk.CTkFrame(self.console_frame, fg_color="#111827", height=36, corner_radius=12)
        self.console_header.grid(row=0, column=0, sticky="ew")
        self.console_header.grid_columnconfigure(1, weight=1)

        self.lbl_console_title = ctk.CTkLabel(
            self.console_header, text="  Terminal Background Output (python main.py)",
            font=ctk.CTkFont(size=11), text_color="#9ca3af"
        )
        self.lbl_console_title.grid(row=0, column=0, padx=10, pady=8, sticky="w")

        self.btn_limpar = ctk.CTkButton(
            self.console_header, text="Limpar", command=self.limpar_console,
            width=60, height=24, font=ctk.CTkFont(size=10), fg_color="#1f2937", hover_color="#374151"
        )
        self.btn_limpar.grid(row=0, column=1, padx=10, pady=8, sticky="e")

        self.text_console = ctk.CTkTextbox(
            self.console_frame, fg_color="transparent", font=ctk.CTkFont(size=11), text_color="#e5e7eb"
        )
        self.text_console.grid(row=1, column=0, padx=10, pady=10, sticky="nsew")
        self.text_console.insert(
            "0.0",
            "[INFO] Sistema OPEE Automation inicializado com sucesso.\n"
            "[INFO] Pronto para iniciar a automação visual via Playwright CDP.\n"
        )
        self.text_console.configure(state="disabled")

        # Redirecionador de print() para a tela do terminal
        sys.stdout = ConsoleRedirector(self)

    def criar_card_metrica(self, parent, titulo, valor_inicial, coluna):
        card = ctk.CTkFrame(
            parent, fg_color="#111827", corner_radius=10, border_width=1, border_color="#1f2937", height=75
        )
        card.grid(row=0, column=coluna, padx=6, sticky="ew")
        card.grid_propagate(False)
        card.grid_columnconfigure(0, weight=1)

        lbl_t = ctk.CTkLabel(card, text=titulo, font=ctk.CTkFont(size=11), text_color="#9ca3af")
        lbl_t.grid(row=0, column=0, padx=12, pady=(10, 0), sticky="w")

        lbl_v = ctk.CTkLabel(
            card, text=valor_inicial, font=ctk.CTkFont(size=20, weight="bold"), text_color="#ffffff"
        )
        lbl_v.grid(row=1, column=0, padx=12, pady=(0, 10), sticky="w")
        card.valor_label = lbl_v
        return card

    def mudar_modo(self, modo):
        self.modo_var.set(modo)
        cor_ativa = "#2563eb"
        cor_inativa = "#1f2937"
        self.btn_m_busca.configure(fg_color=cor_ativa if modo == "busca" else cor_inativa)
        self.btn_m_planilha.configure(fg_color=cor_ativa if modo == "planilha" else cor_inativa)
        self.btn_m_offline.configure(fg_color=cor_ativa if modo == "offline" else cor_inativa)

        self.frame_busca.grid_forget()
        self.frame_planilha.grid_forget()

        if modo == "busca":
            self.frame_busca.grid(row=0, column=0, sticky="ew")
        elif modo == "planilha":
            self.frame_planilha.grid(row=0, column=0, sticky="ew")
            self.carregar_lotes_planilha()

    def carregar_lotes_planilha(self):
        for widget in self.scroll_lotes.winfo_children():
            widget.destroy()

        self.grupos_planilha = {}
        self.lote_selecionado_var.set("")
        self.lbl_lote_ativo.configure(text="Carregando lotes da planilha...", text_color="#9ca3af")

        def _worker_leitura():
            try:
                sincronizar_concluidos_planilha(CAMINHO_PLANILHA_PADRAO)
                sincronizar_erros_planilha(CAMINHO_PLANILHA_PADRAO)
                grupos = listar_grupos_em_branco(CAMINHO_PLANILHA_PADRAO)
            except Exception as erro:
                self.after(0, lambda e=erro: self.log(f"[ERRO PLANILHA] Falha ao ler planilha: {e}"))
                self.after(0, lambda: self.lbl_lote_ativo.configure(
                    text="Erro ao ler a planilha (veja o log)", text_color="#ef4444"
                ))
                return

            self.grupos_planilha = grupos
            opcoes = [(pref, f"{pref} ({len(lista)} em branco)") for pref, lista in grupos.items()]
            self.after(0, lambda: self._renderizar_lotes_ui(opcoes))

        threading.Thread(target=_worker_leitura, daemon=True).start()

    def _extrair_opcoes_lotes(self, texto_menu: str) -> list[tuple[str, str]]:
        """Extrai opções numeradas ([1] PE-...) ou prefixos (PE-00404) do log da planilha."""
        opcoes: list[tuple[str, str]] = []
        for linha in texto_menu.splitlines():
            limpa = linha.strip()
            if not limpa:
                continue

            # Formato numerado: [1] PE-00404 (12 projetos em branco) ou 1) PE-00404 ...
            m_num = re.match(r"^\[?(\d+)\]?\s*[-.):]?\s+(.+)$", limpa)
            if m_num:
                indice, desc = m_num.group(1), m_num.group(2).strip()
                if indice == "0" and re.search(r"sair|cancelar|voltar", desc, re.IGNORECASE):
                    continue
                opcoes.append((indice, f"[{indice}] {desc}"))
                continue

            # Formato por sigla/prefixo direto: PE-00404 ...
            m_sigla = re.search(r"\b(PE-[A-Za-z0-9_-]+)\b", limpa, re.IGNORECASE)
            if m_sigla and not limpa.startswith("="):
                sigla = m_sigla.group(1)
                if all(v != sigla for v, _ in opcoes):
                    opcoes.append((sigla, limpa))

        return opcoes

    def _renderizar_lotes_ui(self, opcoes: list[tuple[str, str]]):
        self.lotes_disponiveis = opcoes
        for widget in self.scroll_lotes.winfo_children():
            widget.destroy()

        if not opcoes:
            self.lbl_lote_ativo.configure(
                text="Nenhum lote em branco encontrado na planilha.", text_color="#ef4444"
            )
            return

        self.botoes_lotes = {}
        for idx, (valor, rotulo) in enumerate(opcoes):
            btn = ctk.CTkButton(
                self.scroll_lotes,
                text=rotulo,
                anchor="w",
                height=30,
                font=ctk.CTkFont(size=11),
                fg_color="#1f2937",
                hover_color="#374151",
                command=lambda v=valor, r=rotulo: self.selecionar_lote(v, r),
            )
            btn.grid(row=idx, column=0, pady=2, sticky="ew")
            self.botoes_lotes[valor] = btn

        self.lbl_lote_ativo.configure(
            text=f"{len(opcoes)} lote(s) encontrado(s). Clique em um para selecionar.",
            text_color="#fbbf24"
        )

    def selecionar_lote(self, valor: str, rotulo: str):
        self.lote_selecionado_var.set(valor)
        for v, btn in self.botoes_lotes.items():
            btn.configure(fg_color="#2563eb" if v == valor else "#1f2937")
        self.lbl_lote_ativo.configure(text=f"Selecionado: {rotulo}", text_color="#10b981")

    def atualizar_label_copilot(self, valor):
        self.lbl_val_copilot.configure(text=str(int(valor)))

    def atualizar_label_gpt(self, valor):
        self.lbl_val_gpt.configure(text=str(int(valor)))

    def log(self, texto):
        self.text_console.configure(state="normal")
        self.text_console.insert("end", texto + "\n")
        self.text_console.see("end")
        self.text_console.configure(state="disabled")

    def limpar_console(self):
        self.text_console.configure(state="normal")
        self.text_console.delete("0.0", "end")
        self.text_console.configure(state="disabled")

    def atualizar_metrica(self, tipo, valor):
        if tipo == "baixados":
            self.card_baixados.valor_label.configure(text=str(valor))
        elif tipo == "copilot":
            self.card_copilot.valor_label.configure(text=str(valor))
        elif tipo == "gpt":
            self.card_gpt.valor_label.configure(text=str(valor))
        elif tipo == "erros":
            self.card_erros.valor_label.configure(text=str(valor))

    def recuperar_erros(self):
        print("[RECUPERAR] Verificando pastas 02_Em_Analise e 04_Erros...")
        recuperar_pastas_com_erro()
        print("[OK] Recuperação concluída.")

    def iniciar_pipeline(self):
        if self.executando:
            return

        try:
            quantidade = int(self.entry_qtd.get())
            agentes_copilot = int(self.slider_copilot.get())
            agentes_gpt = int(self.slider_gpt.get())
        except ValueError:
            print("[ERRO] Informe valores numéricos válidos para quantidade e agentes.")
            return

        if quantidade <= 0:
            print("[ERRO] A quantidade de projetos deve ser maior que zero.")
            return

        if agentes_copilot + agentes_gpt <= 0:
            print("[ERRO] Informe pelo menos 1 agente ativo entre Copilot e ChatGPT.")
            return

        modo = self.modo_var.get()
        lote_escolhido = self.lote_selecionado_var.get().strip()

        if modo == "planilha" and not lote_escolhido:
            print("[ERRO] Modo PLANILHA selecionado, mas nenhum lote foi escolhido. Clique em um lote na lista.")
            return

        termo = self.entry_termo.get().strip()
        termo_busca = termo if termo else None

        self.executando = True
        self.fase_atual = "iniciando"
        resetar_parada()
        self.btn_iniciar.configure(state="disabled", fg_color="#374151")
        self.btn_parar.configure(state="normal", text="⏹ Parar")

        # Thread síncrona (Playwright Sync API fora de loop asyncio)
        self.thread_execucao = threading.Thread(
            target=self._pipeline_background,
            args=(quantidade, agentes_copilot, agentes_gpt, termo_busca, modo, lote_escolhido),
            daemon=True,
        )
        self.thread_execucao.start()

    def _pipeline_background(self, quantidade, agentes_copilot, agentes_gpt, termo_busca, modo, lote_escolhido):
        try:
            print("=" * 65)
            print(f" INICIANDO ORQUESTRADOR OPEE [Modo: {modo.upper()}]")
            print(f" Parâmetros: {quantidade} projetos | {agentes_copilot} Copilot + {agentes_gpt} ChatGPT")
            print("=" * 65)

            if modo == "offline":
                self.fase_atual = "analise"
                print(f"\n[MODO OFFLINE] Executando pools para até {quantidade} projeto(s) na fila local...")
                res_pools = executar_pools_combinados(
                    agentes_copilot, agentes_gpt, limite_projetos=quantidade
                )
                self.after(0, lambda: self.atualizar_metrica("copilot", res_pools["sucessos_copilot"]))
                self.after(0, lambda: self.atualizar_metrica("gpt", res_pools["sucessos_gpt"]))
                self.after(0, lambda: self.atualizar_metrica("erros", res_pools["falhas_copilot"] + res_pools["falhas_gpt"]))

                if CAMINHO_PLANILHA_PADRAO.exists() and not abortamento_imediato_solicitado():
                    print("\n>>> [PLANILHA] Sincronizando concluídos (ROXO) e erros na planilha...")
                    sincronizar_concluidos_planilha(CAMINHO_PLANILHA_PADRAO)
                    sincronizar_erros_planilha(CAMINHO_PLANILHA_PADRAO)

            elif modo == "planilha":
                projetos_planilha = list(self.grupos_planilha.get(lote_escolhido, []))
                if not projetos_planilha:
                    print("[ERRO] Nenhum projeto retornado para o lote selecionado.")
                    return

                self.fase_atual = "download"
                print(f"\n>>> [ETAPA 1] Coletando projetos do lote '{lote_escolhido}' ({len(projetos_planilha)} candidato(s))...")
                resumo_scraper = executar_scraper(
                    quantidade=quantidade,
                    projetos_planilha=projetos_planilha,
                    caminho_planilha=CAMINHO_PLANILHA_PADRAO,
                )
                baixados = resumo_scraper.get("concluidos", 0)
                self.after(0, lambda: self.atualizar_metrica("baixados", baixados))

                if abortamento_imediato_solicitado():
                    print("\n[ABORTAR] Execução encerrada com segurança na fase de download.")
                    return

                if baixados > 0:
                    self.fase_atual = "analise"
                    print("\n>>> [ETAPA 2] Processando fila com agentes de IA...")
                    res_pools = executar_pools_combinados(agentes_copilot, agentes_gpt)
                    self.after(0, lambda: self.atualizar_metrica("copilot", res_pools["sucessos_copilot"]))
                    self.after(0, lambda: self.atualizar_metrica("gpt", res_pools["sucessos_gpt"]))
                    self.after(0, lambda: self.atualizar_metrica("erros", res_pools["falhas_copilot"] + res_pools["falhas_gpt"]))

                if not abortamento_imediato_solicitado():
                    print("\n>>> [PLANILHA] Sincronizando concluídos (ROXO) e erros na planilha...")
                    sincronizar_concluidos_planilha(CAMINHO_PLANILHA_PADRAO)
                    sincronizar_erros_planilha(CAMINHO_PLANILHA_PADRAO)

            else:
                self.fase_atual = "download"
                print("\n>>> [ETAPA 1] Coletando projetos no OPEE...")
                resumo_scraper = executar_scraper(quantidade=quantidade, termo_busca=termo_busca)
                baixados = resumo_scraper.get("concluidos", 0)
                self.after(0, lambda: self.atualizar_metrica("baixados", baixados))

                if abortamento_imediato_solicitado():
                    print("\n[ABORTAR] Execução encerrada com segurança na fase de download.")
                    return

                if baixados > 0:
                    self.fase_atual = "analise"
                    print("\n>>> [ETAPA 2] Processando fila com agentes de IA...")
                    res_pools = executar_pools_combinados(agentes_copilot, agentes_gpt)
                    self.after(0, lambda: self.atualizar_metrica("copilot", res_pools["sucessos_copilot"]))
                    self.after(0, lambda: self.atualizar_metrica("gpt", res_pools["sucessos_gpt"]))
                    self.after(0, lambda: self.atualizar_metrica("erros", res_pools["falhas_copilot"] + res_pools["falhas_gpt"]))

            print("\n" + "=" * 65)
            if abortamento_imediato_solicitado():
                print(" PIPELINE INTERROMPIDO PELO OPERADOR.")
            else:
                print(" PIPELINE EXECUTADO COM SUCESSO!")
            print("=" * 65)
        except Exception as e:
            print(f"\n[ERRO CRÍTICO NO PIPELINE]: {e}")
        finally:
            self.after(0, self.finalizar_pipeline_ui)

    def parar_pipeline(self):
        if not self.executando:
            return
        print(f"\n[ABORTAR] Sinal de encerramento seguro acionado pelo operador (fase atual: {self.fase_atual})...")
        self.btn_parar.configure(state="disabled", text="⏹ Parando...")
        solicitar_parada(
            "Interrupção manual solicitada pelo operador na interface.",
            abortar_imediatamente=True,
        )

    def finalizar_pipeline_ui(self):
        self.executando = False
        self.fase_atual = "idle"
        self.btn_iniciar.configure(state="normal", fg_color="#2563eb")
        self.btn_parar.configure(state="disabled", text="⏹ Parar")

    def executar_limpeza_abortamento(self):
        """Restaura o sistema para estados estáveis dependendo da fase atual."""
        try:
            # 1. Se estiver processando bots ou se houver pastas em 02_Em_Análise, devolve para 01_Baixados
            if DIR_EM_ANALISE.exists():
                recuperados = 0
                for pasta in DIR_EM_ANALISE.iterdir():
                    if pasta.is_dir():
                        destino = DIR_BAIXADOS / pasta.name
                        if not (pasta / ARQUIVO_SENTINELA).exists():
                            (pasta / ARQUIVO_SENTINELA).touch()
                        if destino.exists():
                            import shutil
                            shutil.rmtree(destino)
                        import shutil
                        shutil.move(str(pasta), str(destino))
                        recuperados += 1
                        print(f"[ABORTAR] Pasta em análise devolvida com segurança para a fila: {pasta.name}")
                if recuperados > 0:
                    print(f"[OK] {recuperados} pasta(s) retornada(s) de '02_Em_Análise' para '{DIR_BAIXADOS.name}'.")

            # 2. Limpeza atômica de downloads parciais/incompletos em 01_Baixados_OPEE (sem o sentinela _PRONTO.flag)
            if DIR_BAIXADOS.exists():
                removidos = 0
                for pasta in DIR_BAIXADOS.iterdir():
                    if pasta.is_dir() and not (pasta / ARQUIVO_SENTINELA).exists():
                        import shutil
                        shutil.rmtree(pasta)
                        removidos += 1
                        print(f"[ABORTAR ATÔMICO] Download incompleto removido da fila: {pasta.name}")
                if removidos > 0:
                    print(f"[OK] Limpeza atômica concluída: {removidos} pasta(s) parcial(is) expurgada(s).")

        except Exception as e:
            print(f"[ERRO] Falha ao executar limpeza de abortamento: {e}")
        finally:
            self.finalizar_pipeline_ui()

    def finalizar_pipeline_ui(self):
        self.executando = False
        self.btn_iniciar.configure(state="normal", fg_color="#2563eb")
        self.btn_parar.configure(state="disabled")


class ConsoleRedirector:
    """Redireciona o stdout do Python para a caixa de texto da interface gráfica."""
    def __init__(self, app):
        self.app = app

    def write(self, mensagem):
        if mensagem.strip():
            self.app.after(0, lambda m=mensagem: self.app.log(m))

    def flush(self):
        pass


if __name__ == "__main__":
    app = OPEEPipelineApp()
    app.mainloop()