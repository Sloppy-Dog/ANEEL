# -*- coding: utf-8 -*-
"""
Projetos Avaliados pela ANEEL - coleta a partir das Notas Técnicas e dos Despachos (PEE).

Lê duas pastas de PDFs:
  * Notas Técnicas: extrai, do nome do arquivo e do texto, o número da NT, o processo, o nº SEI,
    o analista, o mês da última assinatura e, para cada projeto, código, distribuidora,
    tipologia, energia, demanda, RCB, parecer e valor aprovado. A NT é classificada como
    avaliação final, revisão (resposta a manifestação) ou projeto piloto (avaliação inicial).
  * Despachos: extrai o número, a data, o processo, a proponente e o valor reconhecido de
    cada projeto, e confere com a NT correspondente (mesmo código de projeto) se o valor,
    o código e a distribuidora batem.

Gera Projetos_Avaliados_<Mes>_<Ano>.xlsx com as abas:
  Avaliados PEE - <Mês>, Revisões, Pilotos, Despachos, Divergências, Resumo e Controle.

Os nomes padronizados de distribuidoras e tipologias ficam em Equivalencias_Avaliados.xlsx,
na mesma pasta deste script. Se o arquivo não existir, ele é criado com os valores iniciais.

Uso:
    python Coleta_Projetos_Avaliados.py                              -> abre a interface gráfica
    python Coleta_Projetos_Avaliados.py <pasta NTs> <pasta Despachos> [pasta de saída] [--sem-despachos]

Requisitos: pip install -r requirements.txt
"""
from __future__ import annotations

import re
import sys
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import pdfplumber
except ImportError:  # a mensagem aparece na interface e no terminal
    pdfplumber = None

PASTA_SCRIPT = Path(__file__).resolve().parent
ARQ_EQUIVALENCIAS = PASTA_SCRIPT / "Equivalencias_Avaliados.xlsx"

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
         "Setembro", "Outubro", "Novembro", "Dezembro"]
MESES_SEM_ACENTO = {"janeiro": 1, "fevereiro": 2, "marco": 3, "abril": 4, "maio": 5, "junho": 6,
                    "julho": 7, "agosto": 8, "setembro": 9, "outubro": 10, "novembro": 11,
                    "dezembro": 12}

TIPO_AVALIACAO, TIPO_REVISAO, TIPO_PILOTO = "Avaliação final", "Revisão", "Piloto"
TIPO_OUTROS = "Outros"  # NT fora do padrão (recurso, sem código de projeto…): vai para a aba Outros
SEM_DESPACHO = "Pendente"
# Despacho só sai para projeto aprovado. Aprovado parcialmente ou reprovado espera a manifestação
# da distribuidora, uma NT de revisão e, depois, um novo Despacho. Nesses casos o campo Despacho
# recebe o conceito final da NT.
PARECERES_SEM_DESPACHO = ("Aprovado parcialmente", "Reprovado")
TRACO = "–"
TOLERANCIA = 0.01  # diferença máxima aceita entre valores, em R$

# ------------------------------------------------------------------ equivalências (valores iniciais)
# Código do agente = os 5 dígitos do código do projeto (PE-00037-0032/2018 -> 00037).
DISTRIBUIDORAS_INICIAIS = [
    ("00026", "Energisa AC", "Energisa Acre; EAC"),
    ("00032", "Energisa TO", "Energisa Tocantins; ETO"),
    ("00037", "Equatorial MA", "CEMAR; Equatorial Maranhão"),
    ("00039", "ENEL CE", "Enel Ceará; ENEL-CE; COELCE; Companhia Energética do Ceará"),
    ("00044", "Equatorial AL", "CEAL; Equatorial Alagoas"),
    ("00063", "CPFL Paulista", "Companhia Paulista de Força e Luz"),
    ("00069", "CPFL Santa Cruz", "CPFL Jaguari; Companhia Jaguari de Energia"),
    ("00070", "CPFL Mococa", "Companhia Luz e Força de Mococa"),
    ("00071", "CPFL Leste Paulista", "Companhia Leste Paulista de Energia"),
    ("00072", "CPFL Santa Cruz", "Companhia Luz e Força Santa Cruz"),
    ("00073", "CPFL Sul Paulista", "Companhia Sul Paulista de Energia"),
    ("00371", "Equatorial PA", "CELPA; Equatorial Pará"),
    ("00380", "EDP ES", "EDP Espírito Santo; ESCELSA; EDP Espírito Santo Distribuição de Energia"),
    ("00382", "Light", "Light Serviços de Eletricidade; Light S.A"),
    ("00390", "ENEL-D SP", "ENEL SP; ENEL-SP; Enel Distribuição São Paulo; Eletropaulo"),
    ("00396", "RGE SUL", "RGE Sul Distribuidora"),
    ("00397", "RGE", "Rio Grande Energia"),
    ("00399", "HIDROPAN", "Hidroelétrica Panambi"),
    ("00404", "Energisa MS", "Energisa Mato Grosso do Sul"),
    ("00405", "Energisa MT", "EMT; Energisa Mato Grosso"),
    ("02866", "COPEL-DIS", "COPEL-D; COPEL; Copel Distribuição"),
    ("02937", "CPFL Piratininga", "Companhia Piratininga de Força e Luz"),
    ("05160", "Neoenergia Brasília", "Neoenergia Distribuição Brasília; Neoenergia DF; CEB-D; CEB Distribuição"),
    ("05216", "Energisa Sul Sudeste", "Energisa SS; Energisa_Sul_Sudeste"),
    ("05697", "CELESC", "Celesc Distribuição; CELESC-DIS; CELESC-D"),
    ("05707", "CEEE-D", "CEEE Equatorial; Equatorial RS; Companhia Estadual de Distribuição de Energia Elétrica"),
    ("", "CEMIG-D", "CEMIG; CEMIG Distribuição"),
]

# A primeira regra que combinar vale. A busca ignora acentos e maiúsculas.
TIPOLOGIAS_INICIAIS = [
    ("baixa renda", "Baixa Renda"),
    ("gestao energetica", "Gestão Energética Municipal"),
    ("iluminacao publica", "Iluminação Pública"),
    ("educacional", "Educacional"),
    ("poder publico", "Poder Público"),
    ("servicos publicos", "Serviços Públicos"),
    ("servico publico", "Serviços Públicos"),
    ("comerci", "Comércio & Serviços"),
    ("industri", "Industrial"),
    ("rural", "Rural"),
    ("residencial", "Residencial"),
]


# ------------------------------------------------------------------ utilitários de texto
def sem_acento(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "")
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


def chave(s: str) -> str:
    """Texto comparável: sem acento, minúsculo, só letras e números separados por um espaço."""
    return re.sub(r"[^a-z0-9]+", " ", sem_acento(s)).strip()


def num(s) -> float | None:
    """Converte '1.585.307,25', 'R$ 710.998,05', '168,09 MWh/ano' ou '906.0' em número."""
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)
    s = re.sub(r"(?i)r\$|mwh(/ano)?|kw|\s", "", str(s)).strip(".,;:")
    if not re.search(r"\d", s):
        return None
    s = re.sub(r"[^\d.,-]", "", s)
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


RE_COD = re.compile(r"P([EG])\s*-?\s*(\d{5})\s*-\s*(\d{4})\s*[/-]\s*(\d{4})")
RE_PROC = re.compile(r"48500[.\-]\s?\d{6}\s?/\s?\d{4}\s?-\s?\d{2}")


def codigos(texto: str) -> list[str]:
    """Códigos de projeto padronizados (PE-00032-0012-2018 -> PE-00032-0012/2018), sem repetir."""
    vistos: list[str] = []
    for m in RE_COD.finditer(texto or ""):
        c = f"P{m[1]}-{m[2]}-{m[3]}/{m[4]}"
        if c not in vistos:
            vistos.append(c)
    return vistos


def processos(texto: str) -> list[str]:
    vistos: list[str] = []
    for m in RE_PROC.finditer(texto or ""):
        p = re.sub(r"\s", "", m.group(0)).replace("48500-", "48500.")
        if p not in vistos:
            vistos.append(p)
    return vistos


def nome_proprio(s: str) -> str:
    pequenas = {"da", "das", "de", "do", "dos", "e"}
    return " ".join(p if p in pequenas else p.capitalize() for p in s.lower().split())


def ler_pdf(caminho: Path) -> tuple[str, list[list[list[str]]]]:
    """Devolve o texto corrido e as tabelas do PDF."""
    if pdfplumber is None:
        raise RuntimeError("A biblioteca pdfplumber não está instalada.\n"
                           "Instale com:  pip install pdfplumber")
    paginas, tabelas = [], []
    with pdfplumber.open(str(caminho)) as pdf:
        for p in pdf.pages:
            paginas.append(p.extract_text() or "")
            for t in p.extract_tables():
                tabelas.append([[limpa(c or "") for c in linha] for linha in t])
    texto = limpa("\n".join(paginas))
    # remove cabeçalho e rodapé que o navegador põe ao imprimir do SEI
    texto = re.sub(r"(?m)^https?://sei\.aneel.*$|^\d{2}/\d{2}/\d{4},? \d{2}:\d{2}\s+SEI/ANEEL.*$", "",
                   texto)
    return texto, tabelas


def limpa(s: str) -> str:
    # ligaduras (ﬁ, ﬂ) viram letras normais; o "ti" que alguns PDFs do SEI perdem volta a ser "ti"
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"\(cid:\d+\)", "ti", s)
    return s.replace(" ", " ")


def corrido(texto: str) -> str:
    """Texto numa linha só (para frases que quebram de linha)."""
    return re.sub(r"\s+", " ", texto)


# ------------------------------------------------------------------ equivalências
@dataclass
class Equivalencias:
    por_codigo: dict[str, str] = field(default_factory=dict)
    apelidos: list[tuple[str, str]] = field(default_factory=list)  # (chave do apelido, nome padrão)
    tipologias: list[tuple[str, str]] = field(default_factory=list)

    def distribuidora_por_codigo(self, cod: str) -> str | None:
        m = RE_COD.search(cod or "")
        return self.por_codigo.get(m[2]) if m else None

    def distribuidora_por_nome(self, texto: str) -> str | None:
        """Procura no texto o apelido mais longo cadastrado (evita 'CPFL' casar antes de 'CPFL Mococa')."""
        k = f" {chave(texto)} "
        achados = [(len(a), nome) for a, nome in self.apelidos if a and f" {a} " in k]
        return max(achados)[1] if achados else None

    def nomes_de(self, padrao: str) -> list[str]:
        return [a for a, nome in self.apelidos if nome == padrao]

    def tipologia(self, texto: str) -> tuple[str, bool]:
        """(tipologia padronizada, reconhecida?)"""
        k = chave(texto)
        for trecho, padrao in self.tipologias:
            if trecho and chave(trecho) in k:
                return padrao, True
        return (texto or "").strip(), False


def criar_equivalencias(destino: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Distribuidoras"
    ws.append(["Código do Agente", "Nome Padrão", "Outros nomes e siglas (separe por ;)"])
    for linha in DISTRIBUIDORAS_INICIAIS:
        ws.append(list(linha))
    ws2 = wb.create_sheet("Tipologias")
    ws2.append(["Texto na NT contém", "Tipologia padrão"])
    for linha in TIPOLOGIAS_INICIAIS:
        ws2.append(list(linha))
    ws3 = wb.create_sheet("Como usar")
    for t in [
        "Como manter esta tabela",
        "",
        "Distribuidoras",
        "• Código do Agente: os 5 dígitos do meio do código do projeto (PE-00037-0032/2018 → 00037). "
        "É a forma mais segura de reconhecer a distribuidora, porque não muda quando a empresa muda de nome.",
        "• Nome Padrão: o nome que vai para a planilha. Quando a distribuidora mudar de nome, troque só aqui.",
        "• Outros nomes e siglas: como a empresa aparece no nome dos arquivos, nas NTs e nos Despachos "
        "(nome antigo, razão social, sigla). Separe por ponto e vírgula.",
        "• Sem código do agente (ex.: piloto sem código de projeto), a distribuidora é reconhecida pelos nomes.",
        "",
        "Tipologias",
        "• As regras são testadas de cima para baixo; vale a primeira em que o texto da NT contém o trecho.",
        "• Acentos e maiúsculas são ignorados. Por isso 'Baixa Renda' vem antes de 'Residencial'.",
        "• Tipologia não reconhecida é mantida como está na NT e aparece na aba Controle.",
    ]:
        ws3.append([t])
    estiliza_tabela_simples(ws, [18, 26, 80])
    estiliza_tabela_simples(ws2, [26, 30])
    ws3.column_dimensions["A"].width = 120
    ws3["A1"].font = Font(bold=True, size=12)
    for c in ("A3", "A9"):
        ws3[c].font = Font(bold=True)
    wb.save(destino)


def carregar_equivalencias(arq: Path = ARQ_EQUIVALENCIAS) -> Equivalencias:
    if not arq.exists():
        criar_equivalencias(arq)
    wb = load_workbook(arq, read_only=True, data_only=True)
    eq = Equivalencias()
    for linha in wb["Distribuidoras"].iter_rows(min_row=2, values_only=True):
        if not linha or not linha[1]:
            continue
        cod = re.sub(r"\D", "", str(linha[0] or ""))
        padrao = str(linha[1]).strip()
        if cod:
            eq.por_codigo[cod.zfill(5)] = padrao
        nomes = [padrao] + [n for n in re.split(r"[;\n]", str(linha[2] or "")) if n.strip()]
        for n in nomes:
            eq.apelidos.append((chave(n), padrao))
    for linha in wb["Tipologias"].iter_rows(min_row=2, values_only=True):
        if linha and linha[0] and linha[1]:
            eq.tipologias.append((str(linha[0]).strip(), str(linha[1]).strip()))
    wb.close()
    completar_equivalencias(arq, eq)
    return eq


def completar_equivalencias(arq: Path, eq: Equivalencias) -> None:
    """Acrescenta à tabela do usuário as distribuidoras iniciais que ainda não estão nela (código
    novo, ou nome novo quando não há código). Não altera nem apaga as linhas existentes."""
    padroes = {nome for _, nome in eq.apelidos}
    novas = [l for l in DISTRIBUIDORAS_INICIAIS
             if (l[0] and l[0] not in eq.por_codigo) or (not l[0] and l[1] not in padroes)]
    if not novas:
        return
    for cod, padrao, outros in novas:
        if cod:
            eq.por_codigo[cod] = padrao
        for n in [padrao] + [x for x in outros.split(";") if x.strip()]:
            eq.apelidos.append((chave(n), padrao))
    try:
        wb = load_workbook(arq)
        ws = wb["Distribuidoras"]
        for linha in novas:
            ws.append(list(linha))
        wb.save(arq)
    except PermissionError:
        pass  # arquivo aberto no Excel: usa as novas linhas só nesta execução


# ------------------------------------------------------------------ Notas Técnicas
@dataclass
class Projeto:
    codigo: str
    tipologia_nt: str = ""
    energia: float | str | None = None
    demanda: float | str | None = None
    rcb: float | None = None
    parecer: str = ""
    valor: float | None = None
    glosado: float | None = None


@dataclass
class NotaTecnica:
    arquivo: Path
    tipo: str = TIPO_AVALIACAO
    numero: str = ""
    ano: str = ""
    processo: str = ""
    sei: str = ""
    analista: str = ""
    data_assinatura: date | None = None
    distribuidora: str = ""
    titulo: str = ""
    assunto: str = ""
    projetos: list[Projeto] = field(default_factory=list)
    total: float | None = None
    avisos: list[str] = field(default_factory=list)

    @property
    def rotulo(self) -> str:
        return f"NT {self.numero}/{self.ano}" if self.numero else self.arquivo.name


def classificar(texto: str, nome_arquivo: str) -> str:
    inicio = sem_acento(corrido(texto[:2500]))
    nome = sem_acento(nome_arquivo)
    if "piloto" in inicio[:900] or "avaliacao inicial" in inicio or "piloto" in nome:
        return TIPO_PILOTO
    if "recurso" in inicio[:900] or "recurso" in nome:
        return TIPO_OUTROS
    if ("revisao do parecer" in inicio or "manifesta" in nome or "revisao" in inicio[:900]
            or "manifestacao" in inicio[:900]):
        return TIPO_REVISAO
    return TIPO_AVALIACAO


def datas_assinatura(texto: str) -> list[date]:
    datas = []
    for d, m, a in re.findall(r"em\s+(\d{2})/(\d{2})/(\d{4}),?\s+às", texto):
        try:
            datas.append(date(int(a), int(m), int(d)))
        except ValueError:
            pass
    return datas


def analista(texto: str, nome_arquivo: str) -> str:
    m = re.search(r"assinado eletronicamente por\s+([^,]+?),\s+Especialista em Regula", corrido(texto))
    if m:
        return nome_proprio(m[1])
    m = re.search(r"\n\s*([A-ZÁÉÍÓÚÂÊÔÃÕÇ][A-ZÁÉÍÓÚÂÊÔÃÕÇ ]{6,})\s*\n\s*Especialista em Regula", texto)
    if m:
        return nome_proprio(m[1])
    m = re.search(r"SEI_\d+_(?:P[EG]-[\d-]+_)?([A-Za-zÀ-ú]+)_", nome_arquivo)
    return m[1].capitalize() if m else ""


NUMERO_PURO = re.compile(r"^\s*(?:R\$)?\s*\d[\d.,]*\s*(?:MWh(?:/ano)?|kW)?\s*$", re.IGNORECASE)


def valor_celula(c: str):
    """Número, se a célula for só um número (com ou sem unidade); senão o texto (ex.: "Não aplicável")."""
    c = re.sub(r"\s+", " ", c or "").strip()
    if not c:
        return None
    return num(c) if NUMERO_PURO.match(c) else c


def da_linha_do_texto(texto: str, cod: str) -> tuple:
    """Energia e demanda escritas na linha do texto que começa com o código do projeto."""
    m = RE_COD.search(cod)
    padrao = rf"P{m[1]}\s*-?\s*{m[2]}\s*-\s*{m[3]}\s*[/-]\s*{m[4]}([^\n]*)"
    for linha in re.finditer(padrao, texto):
        resto = linha.group(1)
        e = re.search(r"(\d[\d.,]*)\s*MWh", resto)
        d = re.search(r"(\d[\d.,]*)\s*kW\b", resto)
        if e or d or "aplic" in sem_acento(resto):
            na = "Não aplicável" if "nao aplic" in sem_acento(resto) else None
            return (num(e[1]) if e else na), (num(d[1]) if d else na)
    return None, None


def tabela_tipo(t: list[list[str]]) -> str:
    cab = chave(" ".join(t[0])) if t else ""
    if "tipologia" in cab and "projeto" in cab:
        return "resumo"
    if "reconhecido" in cab:
        return "valores"
    return ""


def linhas_tabelas(tabelas, tipo: str) -> list[list[str]]:
    """Linhas de dados das tabelas de um tipo. Uma tabela sem cabeçalho logo após uma tabela
    desse tipo é tratada como continuação dela (tabela que quebrou de página)."""
    linhas, anterior = [], ""
    for t in tabelas:
        tt = tabela_tipo(t)
        if tt == tipo:
            linhas += t[1:]
        elif not tt and anterior == tipo:
            linhas += t
        if tt or not t:
            anterior = tt or anterior
    return linhas


def valores_por_projeto(tabelas) -> tuple[dict[str, tuple[float | None, float | None]], float | None]:
    """{código: (reconhecido, glosado)} e o Total das tabelas de valores."""
    por_cod, total = {}, None
    for linha in linhas_tabelas(tabelas, "valores"):
        cods = codigos(" ".join(linha))
        numeros = [num(c) for c in linha if re.search(r"\d", c) and not RE_COD.search(c)]
        numeros = [n for n in numeros if n is not None]
        tracos = sum(1 for c in linha if c.strip() in ("-", TRACO))
        if cods and numeros:
            por_cod[cods[0]] = (numeros[0], numeros[1] if len(numeros) > 1 else (0.0 if tracos else None))
        elif linha and chave(linha[0]).startswith("total") and numeros:
            total = numeros[0]
        elif not cods and numeros and total is None and len(linha) <= 3:
            # tabela "Empresa | Reconhecido | Glosado" sem código (NT de um projeto só)
            por_cod.setdefault("", (numeros[0], numeros[1] if len(numeros) > 1 else 0.0))
    return por_cod, total


def parecer_padrao(s: str) -> str:
    k = sem_acento(s)
    if "reprovad" in k:
        return "Reprovado"
    if "parcial" in k:
        return "Aprovado parcialmente"
    if "aprovad" in k:
        return "Aprovado"
    return s.strip()


def busca(padroes: list[str], texto: str) -> str | None:
    for p in padroes:
        m = re.search(p, texto, flags=re.IGNORECASE)
        if m:
            return m.group(1)
    return None


def busca_exata(padrao: str, texto: str) -> str | None:
    """Como busca(), mas respeitando maiúsculas (ex.: tipologia começa com letra maiúscula)."""
    m = re.search(padrao, texto)
    return m.group(1) if m else None


ATE_FIM_FRASE = r"(?:(?!\.\s)[^\n]){0,70}?"

# Formas de escrever energia e demanda no texto corrido. Vale a que aparece primeiro.
PADROES_ENERGIA = [
    r"econom(?:ia|izada)" + ATE_FIM_FRASE + r"(\d[\d.,]*)\s*MWh",        # economia total de X MWh
    r"(\d[\d.,]*)\s*MWh(?:/ano)?\s+de\s+(?:energia\s+economizada|economia)",  # X MWh/ano de economia
]
PADROES_DEMANDA = [
    r"demanda" + ATE_FIM_FRASE + r"(\d[\d.,]*)\s*kW\b",                  # demanda retirada de X kW
    r"(\d[\d.,]*)\s*kW\s+de\s+(?:redu[çc][ãa]o\s+de\s+demanda|demanda)",  # X kW de redução de demanda
]


def primeira(padroes: list[str], texto: str) -> str | None:
    """Número da menção que aparece primeiro no texto, entre todos os padrões."""
    achados = [m for p in padroes for m in [re.search(p, texto, re.IGNORECASE)] if m]
    return min(achados, key=lambda m: m.start()).group(1) if achados else None


def secao_beneficios(t: str) -> str:
    """Trecho da seção BENEFÍCIOS até o próximo título em maiúsculas; o texto todo se não houver."""
    m = re.search(r"BENEF[ÍI]CIOS\b", t)
    if not m:
        return t
    fim = re.search(r"\b(?:[IVX]+\s*-\s*)?(?:RAZOABILIDADE|VIABILIDADE|MEDI[ÇC][ÃA]O E VERIFICA)", t[m.end():])
    return t[m.end(): m.end() + (fim.start() if fim else 3000)]


RE_CONCEITO = re.compile(
    r"(?:deve ser|deve receber o conceito de|conceito(?: de)?|recomenda[çc][ãa]o final [ée] de|"
    r"projetos? foi|podendo ser considerados?)\s+[\"“”']?"
    r"(aprovad[oa]s?(?:\s+(?:totalmente|parcialmente))?|reprovad[oa]s?)", re.IGNORECASE)


def conceito_final(t: str) -> str:
    """Conceito final da NT: a última menção na seção de conclusão (ou no texto todo, se não houver).
    Na NT de revisão, o conceito antigo citado nos fatos é ignorado."""
    k = sem_acento(t)
    ini = max(k.rfind("da conclusao"), k.rfind("parecer conclusivo"))
    achados = RE_CONCEITO.findall(t[ini:] if ini > 0 else t) or RE_CONCEITO.findall(t)
    return parecer_padrao(achados[-1]) if achados else ""


def dados_texto_corrido(t: str) -> dict:
    """Tipologia, energia, demanda, RCB e parecer escritos no corpo da NT."""
    tip = busca([r"classificad[ao] como\s+[\"“”']?([^\"“”',.;()]+)",
                 r"(?:na|da|de) tipologia\s+[\"“”']?([^\"“”',.;()]+)",
                 r"tipologia\s+(?:do projeto\s+)?(?:é|foi)\s+[\"“”']?([^\"“”',.;()]+)"], t) \
        or busca_exata(r"tipologia\s+[\"“”']?([A-ZÁÉÍÓÚÂÊÔ][^\"“”',.;()]+)", t)  # "à tipologia Comércio e Serviços"
    ben = secao_beneficios(t)
    energia = primeira(PADROES_ENERGIA, ben) or primeira(PADROES_ENERGIA, t) \
        or busca([r"(\d[\d.,]*)\s*MWh"], ben if ben is not t else "")
    demanda = primeira(PADROES_DEMANDA, ben) or primeira(PADROES_DEMANDA, t) \
        or busca([r"(\d[\d.,]*)\s*kW\b"], ben if ben is not t else "")
    # RCB do projeto ("global"/"total"); evita o RCB de um uso final ("RCB dos Sistemas de Iluminação")
    rcb = busca([r"RCB\)?\s*(?:global|total)" + ATE_FIM_FRASE + r"(\d+[.,]\d+)",
                 r"RCB\)?\s*do projeto" + ATE_FIM_FRASE + r"(\d+[.,]\d+)",
                 r"rela[çc][ãa]o custo[- ]benef[íi]cio" + ATE_FIM_FRASE + r"(\d+[.,]\d+)"], t)
    par = conceito_final(t)
    return {"tipologia": (tip or "").strip(), "energia": num(energia), "demanda": num(demanda),
            "rcb": num(rcb), "parecer": parecer_padrao(par or "")}


def ler_nota_tecnica(caminho: Path, eq: Equivalencias) -> NotaTecnica:
    texto, tabelas = ler_pdf(caminho)
    t = corrido(texto)
    nt = NotaTecnica(arquivo=caminho)
    if not t.strip():
        nt.avisos.append("PDF sem texto (digitalizado?) – não foi possível ler")
        return nt
    nt.tipo = classificar(texto, caminho.name)

    m = re.search(r"NOTA\s+T[ÉE]CNICA\s+N[º°o.]*\s*(\d+)\s*/\s*(\d{4})", t, re.IGNORECASE)
    if m:
        nt.numero, nt.ano = m[1], m[2]
    else:
        m = re.search(r"Nota_?\s*T\w*cnica_+(\d+)", caminho.name, re.IGNORECASE)
        nt.numero = m[1] if m else ""
        nt.avisos.append("Número da NT não encontrado no texto" + (" (usado o do nome do arquivo)" if m else ""))
    m = re.search(r"Refer[êe]ncia:\s*(?:Processo\s+n[º°]\s*)?(" + RE_PROC.pattern + ")", t)
    procs = processos(m[1]) if m else processos(t)
    nt.processo = procs[0] if procs else ""
    m = re.search(r"SEI\s+n[º°]\s*(\d{6,8})", t) or re.search(r"c[óo]digo verificador\s+(\d+)", t) \
        or re.search(r"_SEI_(\d+)", caminho.name)
    nt.sei = m[1] if m else ""
    nt.analista = analista(texto, caminho.name)
    datas = datas_assinatura(t)
    nt.data_assinatura = max(datas) if datas else None
    if not datas:
        nt.avisos.append("Sem data de assinatura eletrônica – usado o mês predominante")

    cods = codigos(t)
    # distribuidora: pelo código do agente; se não houver, pelo nome (arquivo e início da NT)
    nt.distribuidora = (eq.distribuidora_por_codigo(cods[0]) if cods else None) \
        or eq.distribuidora_por_nome(caminho.stem.replace("_", " ")) \
        or eq.distribuidora_por_nome(t[:1500]) or ""
    if not nt.distribuidora:
        agente = RE_COD.search(cods[0])[2] if cods else "sem código"
        nt.distribuidora = nome_no_arquivo(caminho.name) or "?"
        nt.avisos.append(f"Distribuidora (agente {agente}) não cadastrada em Equivalencias_Avaliados.xlsx")

    m = re.search(r"Assunto:\s*(.+?)\s+(?:I\s*[-–]\s*D[OA]S?\s+OBJETIVO|1\.\s)", t)
    nt.assunto = m[1].strip() if m else ""
    if nt.tipo in (TIPO_AVALIACAO, TIPO_REVISAO) and not cods:
        nt.tipo = TIPO_OUTROS
        nt.avisos.append("Sem código de projeto – NT fora do padrão, enviada para a aba Outros")
    if nt.tipo == TIPO_OUTROS:
        _, total = valores_por_projeto(tabelas)
        valor = total if total is not None else num(busca(
            [r"recomenda-se o reconhecimento do valor" + ATE_FIM_FRASE + r"R\$\s*([\d.,]+)"], t))
        nt.projetos = [Projeto(codigo=", ".join(cods) or "Sem código", parecer=conceito_final(t), valor=valor)]
        return nt

    resumo = {}
    for linha in linhas_tabelas(tabelas, "resumo"):
        c = codigos(" ".join(linha[:2]))
        if not c:
            continue
        cel = [x or "" for x in linha] + [""] * 6
        # colunas: código | tipologia | energia | demanda | RCB | parecer
        p = Projeto(codigo=c[0], tipologia_nt=cel[1], energia=valor_celula(cel[2]),
                    demanda=valor_celula(cel[3]), rcb=num(cel[4]) if NUMERO_PURO.match(cel[4]) else None,
                    parecer=parecer_padrao(cel[5]) if cel[5].strip() else "")
        # célula vazia (o leitor de tabelas às vezes perde a última coluna): busca na linha do texto
        if p.energia is None or p.demanda is None:
            e, d = da_linha_do_texto(texto, c[0])
            p.energia = e if p.energia is None else p.energia
            p.demanda = d if p.demanda is None else p.demanda
        resumo[c[0]] = p
    valores, total = valores_por_projeto(tabelas)
    nt.total = total

    if nt.tipo == TIPO_PILOTO:
        nt.titulo = (busca([r"denominad[oa]\s+[\"“]([^\"”]+)[\"”]",
                            r"Projeto Piloto de Efici[êe]ncia Energ[ée]tica\s+(.+?),\s+proposto"], t) or "").strip()
        d = dados_texto_corrido(t)
        prev = busca([r"custo total\s+(?:es)?ti?mado" + ATE_FIM_FRASE + r"R\$\s*([\d.,]+)",
                      r"custo total" + ATE_FIM_FRASE + r"R\$\s*([\d.,]+)"], t)
        k = sem_acento(t)
        if re.search(r"nao (se encontra )?apta|inapta|nao atende", k[-6000:]):
            parecer = "Não apto"
        elif re.search(r"apta para implementa|recomenda-se pela implantacao", k):
            parecer = "Apto para implementação"
        else:
            parecer = d["parecer"]
        nt.projetos = [Projeto(codigo=cods[0] if cods else "Sem código", tipologia_nt=d["tipologia"],
                               energia=d["energia"], demanda=d["demanda"], rcb=d["rcb"],
                               parecer=parecer, valor=num(prev))]
        if prev is None:
            nt.avisos.append("Valor previsto (custo total estimado) não encontrado")
        return nt

    if resumo:
        geral = conceito_final(t)
        for c, p in resumo.items():
            p.parecer = p.parecer or geral
            if c in valores:
                p.valor, p.glosado = valores[c]
            nt.projetos.append(p)
        for c in valores:  # projeto que só aparece na tabela de valores
            if c and c not in resumo:
                p = Projeto(codigo=c)
                p.valor, p.glosado = valores[c]
                nt.projetos.append(p)
                nt.avisos.append(f"{c} sem linha na tabela-resumo (tipologia/energia/demanda)")
    else:
        d = dados_texto_corrido(t)
        lista = [c for c in cods if c.startswith("PE")] or cods
        if len(lista) > 1:
            nt.avisos.append(f"Texto corrido com {len(lista)} códigos e sem tabela-resumo – conferir manualmente")
        for c in lista or ["Sem código"]:
            p = Projeto(codigo=c, tipologia_nt=d["tipologia"], energia=d["energia"],
                        demanda=d["demanda"], rcb=d["rcb"], parecer=d["parecer"])
            if c in valores:
                p.valor, p.glosado = valores[c]
            elif len(lista) <= 1:
                v = valores.get("", (None, None))
                p.valor = v[0] if v[0] is not None else total
                p.glosado = v[1]
            nt.projetos.append(p)

    # valor ainda vazio (NT de um projeto só): frase "recomenda-se o reconhecimento do valor..."
    if len(nt.projetos) == 1 and nt.projetos[0].valor is None:
        v = busca([r"recomenda-se o reconhecimento do valor(?: total)?(?: investido no projeto)?"
                   r"(?:, ou seja,)?\s+de\s+R\$\s*([\d.,]+)",
                   r"recomenda-se o reconhecimento do valor" + ATE_FIM_FRASE + r"R\$\s*([\d.,]+)"], t)
        nt.projetos[0].valor = num(v)
    if nt.tipo == TIPO_REVISAO:
        par = conceito_final(t)
        for p in nt.projetos:
            p.parecer = par or p.parecer or ""

    # conferências internas da NT
    if total is not None and len(nt.projetos) > 1:
        soma = sum(p.valor or 0 for p in nt.projetos)
        if abs(soma - total) > TOLERANCIA:
            nt.avisos.append(f"Soma dos projetos (R$ {fmt_real(soma)}) diferente do Total da NT "
                             f"(R$ {fmt_real(total)})")
    for p in nt.projetos:
        if p.valor is None:
            nt.avisos.append(f"{p.codigo}: valor aprovado não encontrado")
        if nt.tipo == TIPO_AVALIACAO:
            faltam = [n for n, v in (("tipologia", p.tipologia_nt), ("energia", p.energia),
                                     ("demanda", p.demanda)) if v in (None, "")]
            if faltam:
                nt.avisos.append(f"{p.codigo}: não encontrado(s) {', '.join(faltam)} – conferir manualmente")
    return nt


def nome_no_arquivo(nome: str) -> str:
    """Distribuidora escrita no nome do arquivo (entre o analista e o processo)."""
    m = re.search(r"_SEI_\d+_(?:P[EG]-[\d-]+_)?[A-Za-zÀ-ú]+_(.+?)_48500", nome)
    return m[1].replace("_", " ").strip() if m else ""


# ------------------------------------------------------------------ Despachos
@dataclass
class Despacho:
    arquivo: Path
    numero: str = ""
    data: date | None = None
    processos: list[str] = field(default_factory=list)
    proponente: str = ""
    distribuidora: str = ""
    valores: dict[str, tuple[float | None, float | None]] = field(default_factory=dict)
    total: float | None = None
    glosa_total: float | None = None
    notas: list[str] = field(default_factory=list)  # NTs que casaram com este despacho
    avisos: list[str] = field(default_factory=list)


def ler_despacho(caminho: Path, eq: Equivalencias) -> Despacho:
    texto, tabelas = ler_pdf(caminho)
    t = corrido(texto)
    d = Despacho(arquivo=caminho)
    if not t.strip():
        d.avisos.append("PDF sem texto (digitalizado?) – não foi possível ler")
        return d
    m = re.search(r"DESPACHO\s+N[º°o.]*\s*([\d.]+)\s*,?\s*DE\s+(\d{1,2})\s+DE\s+([A-Za-zÇç]+)\s+DE\s+(\d{4})",
                  t, re.IGNORECASE)
    if m:
        d.numero = m[1].replace(".", "")
        mes = MESES_SEM_ACENTO.get(sem_acento(m[3]))
        if mes:
            d.data = date(int(m[4]), mes, int(m[2]))
    else:
        m = re.search(r"Despacho_+(\d+)", caminho.name, re.IGNORECASE)
        d.numero = m[1] if m else ""
        d.avisos.append("Número/data do Despacho não encontrados no texto")
    d.processos = processos(t)
    d.proponente = (busca([r"cuja proponente [ée] a\s+(.+?),\s*(?:CNPJ|no valor|inscrita)",
                           r"Interessad[oa]:\s*(.+?),\s*(?:CNPJ|Decis)"], t) or "").strip()

    # valores por projeto (tabela) e total
    for linha in linhas_tabelas(tabelas, "valores"):
        cods = codigos(" ".join(linha))
        numeros = [num(c) for c in linha if re.search(r"\d", c) and not RE_COD.search(c)
                   and not re.search(r"\d{2}\.\d{3}\.\d{3}/\d{4}", c)]  # ignora CNPJ
        numeros = [n for n in numeros if n is not None]
        if cods and numeros:
            d.valores[cods[0]] = (numeros[0], numeros[1] if len(numeros) > 1 else None)
        elif linha and chave(linha[0]).startswith("total") and numeros:
            d.total = numeros[0]
            d.glosa_total = numeros[1] if len(numeros) > 1 else None
    if d.total is None:
        d.total = num(busca([r"no valor total de\s+R\$\s*([\d.,]+)", r"reconhecer o (?:valor parcial|total) de\s+R\$\s*([\d.,]+)"], t))
    if d.glosa_total is None:
        d.glosa_total = num(busca([r"glosar o valor de\s+R\$\s*([\d.,]+)"], t))
    cods = [c for c in codigos(t)]
    for c in cods:
        d.valores.setdefault(c, (None, None))
    if len(d.valores) == 1:
        c = next(iter(d.valores))
        if d.valores[c][0] is None:
            d.valores[c] = (d.total, d.glosa_total)
    elif d.valores and all(v[0] is None for v in d.valores.values()):
        d.avisos.append("Despacho sem valor por projeto – conferido só o total")
    if not d.valores:
        d.avisos.append("Nenhum código de projeto encontrado no Despacho")

    d.distribuidora = (eq.distribuidora_por_nome(d.proponente) if d.proponente else None) \
        or (eq.distribuidora_por_codigo(cods[0]) if cods else None) or ""
    return d


# ------------------------------------------------------------------ conferência NT x Despacho
@dataclass
class Divergencia:
    tipo: str
    documento: str
    codigo: str
    distribuidora: str
    na_nt: str
    no_despacho: str
    descricao: str


def fmt_real(v) -> str:
    if v is None:
        return "—"
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def conferir(nts: list[NotaTecnica], despachos: list[Despacho], eq: Equivalencias):
    """Liga cada projeto de NT ao Despacho que tem o mesmo código e confere valor e distribuidora.
    Devolve {(id NT, código): (nº despacho, situação)} e a lista de divergências."""
    por_codigo: dict[str, list[Despacho]] = {}
    for d in despachos:
        for c in d.valores:
            por_codigo.setdefault(c, []).append(d)

    ligacao: dict[tuple[int, str], tuple[str, str]] = {}
    divs: list[Divergencia] = []
    for nt in nts:
        if nt.tipo in (TIPO_PILOTO, TIPO_OUTROS):
            continue
        usados: dict[str, Despacho] = {}
        for p in nt.projetos:
            cands = por_codigo.get(p.codigo, [])
            if not cands:
                if p.parecer in PARECERES_SEM_DESPACHO:
                    ligacao[(id(nt), p.codigo)] = (p.parecer, "Aguardando manifestação")
                else:
                    ligacao[(id(nt), p.codigo)] = (SEM_DESPACHO, "Sem Despacho")
                continue
            # vários despachos com o mesmo código: prefere o do mesmo processo, depois o mais recente
            cands = sorted(cands, key=lambda d: (nt.processo in d.processos, d.data or date.min),
                           reverse=True)
            d = cands[0]
            usados[d.numero] = d
            if nt.rotulo not in d.notas:
                d.notas.append(nt.rotulo)
            problemas = []
            v_desp = d.valores[p.codigo][0]
            if v_desp is not None and p.valor is not None and abs(v_desp - p.valor) > TOLERANCIA:
                problemas.append("Valor diferente")
                divs.append(Divergencia("Valor aprovado", f"{nt.rotulo} × Despacho {d.numero}", p.codigo,
                                        nt.distribuidora, fmt_real(p.valor), fmt_real(v_desp),
                                        f"Diferença de R$ {fmt_real(abs(v_desp - p.valor))}"))
            if d.distribuidora and nt.distribuidora and d.distribuidora != nt.distribuidora:
                problemas.append("Distribuidora diferente")
                divs.append(Divergencia("Distribuidora", f"{nt.rotulo} × Despacho {d.numero}", p.codigo,
                                        nt.distribuidora, nt.distribuidora,
                                        f"{d.distribuidora} ({d.proponente})",
                                        "A proponente do Despacho é outra distribuidora"))
            elif d.proponente and not d.distribuidora:
                problemas.append("Proponente não reconhecida")
                divs.append(Divergencia("Distribuidora", f"{nt.rotulo} × Despacho {d.numero}", p.codigo,
                                        nt.distribuidora, nt.distribuidora, d.proponente,
                                        "Nome da proponente no Despacho não está na tabela de equivalências"))
            if nt.processo and d.processos and nt.processo not in d.processos:
                problemas.append("Processo diferente")
                divs.append(Divergencia("Nº do processo", f"{nt.rotulo} × Despacho {d.numero}", p.codigo,
                                        nt.distribuidora, nt.processo, ", ".join(d.processos),
                                        "O processo citado no Despacho não é o da NT"))
            ligacao[(id(nt), p.codigo)] = (d.numero, "OK" if not problemas else "; ".join(problemas))

        # projeto da NT ausente do Despacho que cobriu os demais projetos dessa NT (código divergente)
        if usados:
            nums = ", ".join(sorted(usados))
            for p in nt.projetos:
                if ligacao.get((id(nt), p.codigo), ("", ""))[0] == SEM_DESPACHO:
                    ligacao[(id(nt), p.codigo)] = (SEM_DESPACHO, f"Código não consta do Despacho {nums}")
                    divs.append(Divergencia("Código do projeto", f"{nt.rotulo} × Despacho {nums}", p.codigo,
                                            nt.distribuidora, p.codigo, "—",
                                            "Código consta da NT, mas não do Despacho dos demais projetos"))

        # Despacho sem valor por projeto: confere o total com a soma dos projetos da NT nesse despacho
        for d in usados.values():
            if all(v[0] is None for v in d.valores.values()) and d.total is not None:
                soma = sum(p.valor or 0 for p in nt.projetos if p.codigo in d.valores)
                if abs(soma - d.total) > TOLERANCIA:
                    divs.append(Divergencia("Valor total", f"{nt.rotulo} × Despacho {d.numero}", "",
                                            nt.distribuidora, fmt_real(soma), fmt_real(d.total),
                                            "Soma dos projetos da NT diferente do total do Despacho"))
                    for p in nt.projetos:
                        if p.codigo in d.valores:
                            n, s = ligacao[(id(nt), p.codigo)]
                            ligacao[(id(nt), p.codigo)] = (n, "Total diferente" if s == "OK" else s + "; Total diferente")
            # código no Despacho que não está na NT
            for c in d.valores:
                if c not in {p.codigo for p in nt.projetos} and not any(
                        c in {q.codigo for q in o.projetos} for o in nts if o is not nt):
                    divs.append(Divergencia("Código do projeto", f"{nt.rotulo} × Despacho {d.numero}", c,
                                            nt.distribuidora, "—", c,
                                            "Código consta do Despacho, mas não de nenhuma NT"))

    for d in despachos:
        if not d.notas:
            divs.append(Divergencia("Despacho sem NT", f"Despacho {d.numero}",
                                    ", ".join(c for c in d.valores), d.distribuidora or d.proponente, "—",
                                    fmt_real(d.total), "Nenhuma NT da pasta tem os códigos deste Despacho"))
    return ligacao, divs


# ------------------------------------------------------------------ planilha
AMARELO = PatternFill("solid", fgColor="FFFF00")
AZUL = PatternFill("solid", fgColor="DDEBF7")
VERMELHO_CLARO = PatternFill("solid", fgColor="FCE4E4")
CINZA_CLARO = PatternFill("solid", fgColor="EDEDED")
FINA = Side(style="thin", color="000000")
BORDA = Border(left=FINA, right=FINA, top=FINA, bottom=FINA)
CENTRO = Alignment(horizontal="center", vertical="center", wrap_text=True)
FMT_NUM = "#,##0.00"
FMT_REAL = '_-"R$"\\ * #,##0.00_-;\\-"R$"\\ * #,##0.00_-;_-"R$"\\ * "-"??_-;_-@_-'
FMT_DATA = "DD/MM/YYYY"


def estiliza_tabela_simples(ws, larguras) -> None:
    for i, w in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = AMARELO
        c.border = BORDA
        c.alignment = CENTRO
    ws.freeze_panes = "A2"


def escreve_tabela(ws, colunas, larguras, linhas, formatos, linha_ini=1, destaque=None) -> int:
    for j, (nome, w) in enumerate(zip(colunas, larguras), 1):
        c = ws.cell(linha_ini, j, nome)
        c.font, c.fill, c.border, c.alignment = Font(bold=True), AMARELO, BORDA, CENTRO
        ws.column_dimensions[get_column_letter(j)].width = w
    r = linha_ini
    for r, valores in enumerate(linhas, linha_ini + 1):
        for j, v in enumerate(valores, 1):
            c = ws.cell(r, j, v)
            c.border = BORDA
            c.alignment = CENTRO
            if formatos[j - 1] and isinstance(v, (int, float)) or (formatos[j - 1] and isinstance(v, str) and v.startswith("=")):
                c.number_format = formatos[j - 1]
            if isinstance(v, date):
                c.number_format = FMT_DATA
        cor = destaque(valores) if destaque else None
        if cor:
            for j in range(1, len(colunas) + 1):
                ws.cell(r, j).fill = cor
    ws.freeze_panes = ws.cell(linha_ini + 1, 1)
    if linhas:
        ws.auto_filter.ref = f"A{linha_ini}:{get_column_letter(len(colunas))}{r}"
    return r


def cor_situacao(sit) -> PatternFill | None:
    """Cinza: ainda sem Despacho (normal). Vermelho: divergência ou aviso."""
    if sit in ("", "OK"):
        return None
    return CINZA_CLARO if sit in ("Sem Despacho", "Sem NT correspondente", "Aguardando manifestação") \
        else VERMELHO_CLARO


def valor_ou_traco(v):
    return v if v not in (None, "") else TRACO


def mes_de(nt: NotaTecnica, mes_padrao: tuple[int, int]) -> str:
    return MESES[(nt.data_assinatura.month if nt.data_assinatura else mes_padrao[1]) - 1]


def gerar_planilha(destino: Path, nts, despachos, ligacao, divs, eq, mes_padrao, controle) -> dict:
    wb = Workbook()
    nome_mes = MESES[mes_padrao[1] - 1]
    ws = wb.active
    ws.title = f"Avaliados PEE - {nome_mes}"[:31]

    # ---- aba principal
    cols = ["Nota Técnica", "Despacho", "Mês de Avaliação", "Distribuidora", "Codigo do Projeto",
            "Tipologia", "Energia Economizada (Mwh)", "Demanda Retirada (kw)", "Valor Aprovado",
            "Custo de Energia Evitada (R$/MWh/ano)", "Nº do Processo", "RCB", "Parecer", "Analista",
            "Nº SEI", "Conferência com Despacho"]
    larg = [18, 24, 20.5, 29.7, 23, 29.7, 20, 20, 20, 25, 24, 9, 22, 34, 12, 34]
    fmts = [None, None, None, None, None, None, FMT_NUM, FMT_NUM, FMT_REAL, FMT_NUM, None, FMT_NUM,
            None, None, None, None]
    avaliacoes = [n for n in nts if n.tipo == TIPO_AVALIACAO]
    linhas, tip_nao = [], set()
    for nt in sorted(avaliacoes, key=lambda n: (int(n.numero or 0))):
        for p in nt.projetos:
            tip, ok = eq.tipologia(p.tipologia_nt)
            if not ok and p.tipologia_nt:
                tip_nao.add(p.tipologia_nt)
            desp, sit = ligacao.get((id(nt), p.codigo), (SEM_DESPACHO, "Sem Despacho"))
            linhas.append([int(nt.numero) if nt.numero.isdigit() else nt.numero,
                           int(desp) if str(desp).isdigit() else desp, mes_de(nt, mes_padrao),
                           nt.distribuidora, p.codigo, tip or TRACO, valor_ou_traco(p.energia),
                           valor_ou_traco(p.demanda), p.valor, None, nt.processo, p.rcb, p.parecer,
                           nt.analista, nt.sei, sit])
    for i, l in enumerate(linhas, 2):
        g = l[6]
        l[9] = f"=I{i}/G{i}" if isinstance(g, (int, float)) and g else TRACO
    ult = escreve_tabela(ws, cols, larg, linhas, fmts, destaque=lambda v: cor_situacao(v[-1]))
    for r in range(2, ult + 1):
        ws.cell(r, 9).border = Border(left=Side(style="medium"), right=Side(style="medium"),
                                      top=FINA, bottom=FINA)
    # soma e projetos por despacho
    r = ult + 2
    ws.cell(r, 6, "SOMA").font = Font(bold=True)
    for j, L in ((7, "G"), (8, "H"), (9, "I")):
        c = ws.cell(r, j, f"=SUM({L}2:{L}{max(ult, 2)})")
        c.font, c.number_format = Font(bold=True), FMT_REAL if j == 9 else FMT_NUM
    r += 3
    cont = Counter(l[1] for l in linhas)
    ws.cell(r, 1, "Despacho").font = Font(bold=True)
    ws.cell(r, 2, "Nº de Projetos").font = Font(bold=True)
    for c in (ws.cell(r, 1), ws.cell(r, 2)):
        c.fill, c.border, c.alignment = AZUL, BORDA, CENTRO
    for k, (desp, n) in enumerate(sorted(cont.items(), key=lambda x: str(x[0])), r + 1):
        ws.cell(k, 1, desp).border = BORDA
        ws.cell(k, 2, n).border = BORDA
    k = r + len(cont) + 1
    ws.cell(k, 1, "Total Geral").font = Font(bold=True)
    ws.cell(k, 2, len(linhas)).font = Font(bold=True)
    n_desp = len({l[1] for l in linhas if l[1] not in (SEM_DESPACHO,) + PARECERES_SEM_DESPACHO})
    ws.cell(r, 4, f"{n_desp} Despachos")
    ws.cell(r + 1, 4, f"{len(avaliacoes)} Notas Técnicas")
    ws.cell(r + 2, 4, f"{len(linhas)} Projetos")

    # ---- Revisões
    wr = wb.create_sheet("Revisões")
    cols_r = ["Arquivo", "Mês de Avaliação", "Codigo do Projeto", "Distribuidora", "Valor Aprovado",
              "Despacho", "Nº do Processo", "Parecer", "Analista", "Nº SEI", "Conferência com Despacho"]
    lin_r = []
    for nt in sorted([n for n in nts if n.tipo == TIPO_REVISAO], key=lambda n: int(n.numero or 0)):
        for p in nt.projetos:
            desp, sit = ligacao.get((id(nt), p.codigo), (SEM_DESPACHO, "Sem Despacho"))
            lin_r.append([nt.rotulo, mes_de(nt, mes_padrao), p.codigo, nt.distribuidora, p.valor,
                          int(desp) if str(desp).isdigit() else desp, nt.processo, p.parecer,
                          nt.analista, nt.sei, sit])
    escreve_tabela(wr, cols_r, [16, 18, 23, 26, 20, 24, 24, 22, 34, 12, 34], lin_r,
                   [None, None, None, None, FMT_REAL] + [None] * 6, destaque=lambda v: cor_situacao(v[-1]))
    soma_simples(wr, len(lin_r), "E")

    # ---- Pilotos
    wp = wb.create_sheet("Pilotos")
    cols_p = ["Arquivo", "Mês de Avaliação", "Codigo do Projeto", "Distribuidora", "Valor Previsto",
              "Título do Projeto", "Tipologia", "Energia Prevista (MWh/ano)", "Demanda Prevista (kW)",
              "RCB", "Parecer", "Nº do Processo", "Analista", "Nº SEI"]
    lin_p = []
    for nt in sorted([n for n in nts if n.tipo == TIPO_PILOTO], key=lambda n: int(n.numero or 0)):
        for p in nt.projetos:
            tip, _ = eq.tipologia(p.tipologia_nt)
            lin_p.append([nt.rotulo, mes_de(nt, mes_padrao), p.codigo, nt.distribuidora, p.valor,
                          nt.titulo, tip or TRACO, valor_ou_traco(p.energia), valor_ou_traco(p.demanda),
                          p.rcb, p.parecer, nt.processo, nt.analista, nt.sei])
    escreve_tabela(wp, cols_p, [16, 18, 20, 22, 20, 40, 20, 16, 16, 9, 24, 24, 34, 12], lin_p,
                   [None, None, None, None, FMT_REAL, None, None, FMT_NUM, FMT_NUM, FMT_NUM,
                    None, None, None, None])
    soma_simples(wp, len(lin_p), "E")

    # ---- Outros (NTs fora do padrão)
    wo = wb.create_sheet("Outros")
    cols_o = ["Arquivo", "Mês de Avaliação", "Codigo do Projeto", "Distribuidora", "Valor",
              "Assunto", "Conceito", "Nº do Processo", "Analista", "Nº SEI", "Motivo", "Nome do arquivo"]
    lin_o = []
    for nt in sorted([n for n in nts if n.tipo == TIPO_OUTROS], key=lambda n: int(n.numero or 0)):
        p = nt.projetos[0] if nt.projetos else Projeto(codigo="Sem código")
        motivo = "Recurso" if "recurso" in sem_acento(nt.assunto + " " + nt.arquivo.name) \
            else "Sem código de projeto"
        lin_o.append([nt.rotulo, mes_de(nt, mes_padrao), p.codigo, nt.distribuidora, p.valor,
                      nt.assunto, p.parecer, nt.processo, nt.analista, nt.sei, motivo, nt.arquivo.name])
    escreve_tabela(wo, cols_o, [16, 18, 22, 22, 20, 60, 22, 24, 34, 12, 22, 60], lin_o,
                   [None, None, None, None, FMT_REAL] + [None] * 7)

    # ---- Despachos
    wd = wb.create_sheet("Despachos")
    cols_d = ["Despacho", "Data", "Proponente (texto do Despacho)", "Distribuidora", "Nº do Processo",
              "Codigo do Projeto", "Valor Reconhecido", "Valor Glosado", "Nota Técnica", "Situação"]
    lin_d = []
    for d in sorted(despachos, key=lambda d: int(d.numero or 0)):
        sit = "OK" if d.notas else "Sem NT correspondente"
        if d.avisos:
            sit = "; ".join([sit] + d.avisos) if sit != "OK" else "; ".join(d.avisos)
        for c, (v, g) in (d.valores.items() or [("", (d.total, d.glosa_total))]):
            lin_d.append([int(d.numero) if d.numero.isdigit() else d.numero, d.data, d.proponente,
                          d.distribuidora or "?", ", ".join(d.processos), c, v, g,
                          ", ".join(d.notas) or "—", sit])
    escreve_tabela(wd, cols_d, [12, 12, 45, 22, 24, 23, 20, 16, 16, 40], lin_d,
                   [None, FMT_DATA, None, None, None, None, FMT_REAL, FMT_REAL, None, None],
                   destaque=lambda v: cor_situacao(v[-1]))

    # ---- Divergências
    wv = wb.create_sheet("Divergências")
    cols_v = ["Tipo", "Documentos", "Codigo do Projeto", "Distribuidora", "Na NT", "No Despacho",
              "Descrição"]
    lin_v = [[x.tipo, x.documento, x.codigo, x.distribuidora, x.na_nt, x.no_despacho, x.descricao]
             for x in divs]
    if not lin_v:
        lin_v = [["Nenhuma divergência encontrada", "", "", "", "", "", ""]]
    escreve_tabela(wv, cols_v, [20, 30, 23, 22, 22, 30, 55], lin_v, [None] * 7)

    # ---- Resumo
    wz = wb.create_sheet("Resumo")
    proj_r = sum(len(n.projetos) for n in nts if n.tipo == TIPO_REVISAO)
    resumo = [
        ("Mês de referência", f"{nome_mes}/{mes_padrao[0]}"),
        ("Avaliações novas (Notas Técnicas de avaliação final)", len(avaliacoes)),
        ("Projetos avaliados", len(linhas)),
        ("Valor aprovado nas avaliações (R$)", sum(l[8] or 0 for l in linhas)),
        ("Revisões (NTs de resposta a manifestação)", len([n for n in nts if n.tipo == TIPO_REVISAO])),
        ("Projetos revisados", proj_r),
        ("Pilotos avaliados (avaliação inicial)", len([n for n in nts if n.tipo == TIPO_PILOTO])),
        ("Valor previsto nos pilotos (R$)", sum(l[4] or 0 for l in lin_p)),
        ("Outros (NTs fora do padrão: recursos, sem código…)", len(lin_o)),
        ("Despachos lidos", len(despachos)),
        ("Projetos sem Despacho", sum(1 for l in linhas if l[1] == SEM_DESPACHO)
         + sum(1 for l in lin_r if l[5] == SEM_DESPACHO)),
        ("Aprovados parcialmente ou reprovados (aguardando manifestação)",
         sum(1 for l in linhas if l[1] in PARECERES_SEM_DESPACHO)),
        ("Divergências NT × Despacho", len(divs)),
    ]
    wz.append(["Indicador", "Valor"])
    for k_, v in resumo:
        wz.append([k_, v])
    estiliza_tabela_simples(wz, [55, 22])
    for r_ in (5, 9):
        wz.cell(r_, 2).number_format = FMT_REAL

    # ---- Controle
    wc = wb.create_sheet("Controle")
    lin_c = []
    for x in controle:
        lin_c.append(x)
    for t in sorted(tip_nao):
        lin_c.append(["—", "Tipologia", "", "", "", "", f"Tipologia não reconhecida, mantida como na NT: "
                                                        f"\"{t}\". Inclua uma regra em Equivalencias_Avaliados.xlsx"])
    escreve_tabela(wc, ["Arquivo", "Pasta", "Tipo identificado", "Documento", "Mês", "Projetos", "Observações"],
                   [70, 12, 18, 16, 12, 10, 80], lin_c, [None] * 7,
                   destaque=lambda v: None if v[-1] in ("", "OK") else VERMELHO_CLARO)

    try:
        wb.save(destino)
    except PermissionError:
        raise ErroDeEntrada(f"Não foi possível gravar a planilha:\n{destino}\n\n"
                            "Ela provavelmente está aberta no Excel. Feche o arquivo e tente de novo.")
    return {"projetos": len(linhas), "avaliacoes": len(avaliacoes), "revisoes": len(lin_r),
            "pilotos": len(lin_p), "outros": len(lin_o), "despachos": len(despachos), "divergencias": divs,
            "tipologias_nao_reconhecidas": sorted(tip_nao), "valor": sum(l[8] or 0 for l in linhas)}


def soma_simples(ws, n, coluna) -> None:
    if not n:
        return
    r = n + 3
    ws.cell(r, 4, "SOMA").font = Font(bold=True)
    c = ws.cell(r, ord(coluna) - 64, f"=SUM({coluna}2:{coluna}{n + 1})")
    c.font, c.number_format = Font(bold=True), FMT_REAL


# ------------------------------------------------------------------ processamento
def listar_pdfs(pasta: Path) -> list[Path]:
    return sorted(p for p in pasta.rglob("*") if p.suffix.lower() == ".pdf" and not p.name.startswith("~$"))


def sem_repetidos(docs: list, chave_doc, inicio_padrao: str):
    """Mantém um documento por número. Entre cópias, prefere o arquivo de nome padrão
    ("Nota…"/"Despacho…") e com data de assinatura. Devolve (mantidos, [(repetido, mantido)])."""
    def preferencia(d):
        nome = sem_acento(d.arquivo.name).replace("_", " ").strip()
        return (not nome.startswith(inicio_padrao), getattr(d, "data_assinatura", 1) is None, nome)

    grupos: dict = {}
    for d in docs:
        k = chave_doc(d)
        grupos.setdefault(k if k and k[0] else id(d), []).append(d)  # sem número: nunca é repetido
    mantidos, repetidos = [], []
    for grupo in grupos.values():
        grupo.sort(key=preferencia)
        mantidos.append(grupo[0])
        repetidos += [(x, grupo[0]) for x in grupo[1:]]
    ordem = {id(d): i for i, d in enumerate(docs)}
    return sorted(mantidos, key=lambda d: ordem[id(d)]), repetidos


class ErroDeEntrada(Exception):
    """Problema nas pastas ou arquivos escolhidos pelo usuário (mensagem pronta para a tela)."""


class SemDespachos(ErroDeEntrada):
    """A pasta de Despachos não tem nenhum Despacho. A interface pode perguntar se segue sem conferência."""


def identificar_pdf(caminho: Path) -> str:
    """Olha só a primeira página e diz o que o PDF é: "NT", "Despacho", "Sem texto" ou "Outro"."""
    try:
        with pdfplumber.open(str(caminho)) as pdf:
            texto = limpa(pdf.pages[0].extract_text() or "") if pdf.pages else ""
    except Exception:
        return "Ilegível"
    if not texto.strip():
        return "Sem texto"
    t = corrido(texto)
    # o título do documento vem antes de qualquer citação a outro documento
    nt = re.search(r"NOTA\s+T[ÉE]CNICA\s+N[º°o.]*\s*\d", t, re.IGNORECASE)
    desp = re.search(r"DESPACHO\s+N[º°o.]*\s*\d", t, re.IGNORECASE)
    if nt and (not desp or nt.start() < desp.start()):
        return "NT"
    if desp:
        return "Despacho"
    return "Outro"


def _resumo_tipos(cont: Counter) -> str:
    nomes = {"NT": "Notas Técnicas", "Despacho": "Despachos", "Sem texto": "PDFs sem texto (digitalizados)",
             "Outro": "outros documentos", "Ilegível": "PDFs que não abrem"}
    return ", ".join(f"{n} {nomes[k]}" for k, n in cont.most_common()) or "nenhum PDF"


def verificar_entradas(pasta_nt: Path, pasta_desp: Path, progresso=None,
                       permitir_sem_despachos: bool = False):
    """Confere as pastas antes do processamento. Levanta ErroDeEntrada com explicação quando a pasta
    está errada e devolve (PDFs de NT, PDFs de Despacho, linhas para o Controle)."""
    for p, nome in ((pasta_nt, "Notas Técnicas"), (pasta_desp, "Despachos")):
        if not str(p).strip() or not p.is_dir():
            raise ErroDeEntrada(f"A pasta de {nome} não existe ou não foi escolhida:\n{p}")
    a, b = pasta_nt.resolve(), pasta_desp.resolve()
    if a == b:
        raise ErroDeEntrada("A mesma pasta foi escolhida para as Notas Técnicas e para os Despachos.\n"
                            "Separe os PDFs em duas pastas e escolha cada uma no seu passo.")
    if a in b.parents or b in a.parents:
        dentro, fora = ("Despachos", "Notas Técnicas") if a in b.parents else ("Notas Técnicas", "Despachos")
        raise ErroDeEntrada(f"A pasta de {dentro} está dentro da pasta de {fora}.\n"
                            "Como as subpastas também são lidas, os documentos se misturariam. "
                            "Use duas pastas separadas.")

    arq_nt, arq_desp = listar_pdfs(pasta_nt), listar_pdfs(pasta_desp)
    if not arq_nt:
        raise ErroDeEntrada(f"Nenhum arquivo PDF na pasta de Notas Técnicas:\n{pasta_nt}\n\n"
                            "Confira se escolheu a pasta certa.")

    total = len(arq_nt) + len(arq_desp)
    tipos: dict[Path, str] = {}
    for i, arq in enumerate(arq_nt + arq_desp, 1):
        if progresso:
            progresso(i, total, f"verificando {arq.name}")
        tipos[arq] = identificar_pdf(arq)
    c_nt = Counter(tipos[x] for x in arq_nt)
    c_desp = Counter(tipos[x] for x in arq_desp)

    if c_nt["NT"] == 0 and c_desp["Despacho"] == 0 and c_nt["Despacho"] and c_desp["NT"]:
        raise ErroDeEntrada("As pastas parecem TROCADAS: a pasta escolhida para as Notas Técnicas tem "
                            f"{c_nt['Despacho']} Despacho(s), e a pasta dos Despachos tem {c_desp['NT']} NT(s).\n\n"
                            "Troque as pastas dos passos 1 e 2.")
    if c_nt["NT"] == 0:
        dica = ("Parece que foi escolhida a pasta de Despachos." if c_nt["Despacho"]
                else "Confira se escolheu a pasta certa.")
        raise ErroDeEntrada(f"Nenhuma Nota Técnica encontrada na pasta de Notas Técnicas:\n{pasta_nt}\n\n"
                            f"Encontrado: {_resumo_tipos(c_nt)}.\n{dica}")
    if c_desp["Despacho"] == 0:
        if c_desp["NT"]:
            raise ErroDeEntrada(f"A pasta de Despachos não tem nenhum Despacho:\n{pasta_desp}\n\n"
                                f"Encontrado: {_resumo_tipos(c_desp)}.\n"
                                "Parece que foi escolhida uma pasta de Notas Técnicas.")
        if not permitir_sem_despachos:
            raise SemDespachos(f"A pasta de Despachos não tem nenhum Despacho:\n{pasta_desp}\n\n"
                               f"Encontrado: {_resumo_tipos(c_desp)}.\n"
                               "Sem Despachos, a planilha sai sem a conferência NT × Despacho.")

    # documentos na pasta errada ou não reconhecidos: ficam de fora, com aviso
    controle, usar_nt, usar_desp = [], [], []
    explica = {"Despacho": "Despacho na pasta de Notas Técnicas – ignorado. Mova-o para a pasta de Despachos",
               "Sem texto": "PDF sem texto (digitalizado?) – ignorado",
               "Outro": "Não parece ser Nota Técnica nem Despacho – ignorado",
               "Ilegível": "O PDF não pôde ser aberto – ignorado"}
    for arq in arq_nt:
        if tipos[arq] == "NT":
            usar_nt.append(arq)
        else:
            controle.append([arq.name, "NT", tipos[arq], "", "", 0, explica[tipos[arq]]])
    explica["NT"] = "Nota Técnica na pasta de Despachos – ignorada. Mova-a para a pasta de Notas Técnicas"
    explica["Despacho"] = ""
    for arq in arq_desp:
        if tipos[arq] == "Despacho":
            usar_desp.append(arq)
        else:
            controle.append([arq.name, "Despacho", tipos[arq], "", "", 0, explica[tipos[arq]]])
    return usar_nt, usar_desp, controle


def processar(pasta_nt: Path, pasta_desp: Path, pasta_saida: Path | None = None,
              progresso=None, permitir_sem_despachos: bool = False) -> dict:
    if pdfplumber is None:
        raise ErroDeEntrada("A biblioteca pdfplumber não está instalada.\n"
                            "Instale com:  pip install -r requirements.txt")
    pasta_nt, pasta_desp = Path(pasta_nt), Path(pasta_desp)
    arq_nt, arq_desp, erros = verificar_entradas(pasta_nt, pasta_desp, progresso, permitir_sem_despachos)

    pasta_saida = Path(pasta_saida) if pasta_saida else pasta_nt.parent
    try:
        pasta_saida.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise ErroDeEntrada(f"Não foi possível usar a pasta de saída:\n{pasta_saida}\n\n{e}")
    eq = carregar_equivalencias()

    total = len(arq_nt) + len(arq_desp)
    nts, despachos = [], []
    for i, a in enumerate(arq_nt, 1):
        if progresso:
            progresso(i, total, a.name)
        try:
            nts.append(ler_nota_tecnica(a, eq))
        except Exception as e:  # um PDF com problema não para o lote
            erros.append([a.name, "NT", "Erro", "", "", 0, f"Erro ao ler: {e}"])
    for i, a in enumerate(arq_desp, len(arq_nt) + 1):
        if progresso:
            progresso(i, total, a.name)
        try:
            despachos.append(ler_despacho(a, eq))
        except Exception as e:
            erros.append([a.name, "Despacho", "Erro", "", "", 0, f"Erro ao ler: {e}"])

    nts, rep_nt = sem_repetidos(nts, lambda n: (n.numero, n.ano), "nota")
    despachos, rep_desp = sem_repetidos(despachos, lambda d: d.numero, "despacho")
    for x, mantido in rep_nt + rep_desp:
        doc = x.rotulo if isinstance(x, NotaTecnica) else f"Despacho {x.numero}"
        erros.append([x.arquivo.name, "NT" if isinstance(x, NotaTecnica) else "Despacho",
                      getattr(x, "tipo", "Despacho"), doc, "", 0,
                      f"Repetido – mesmo documento do arquivo {mantido.arquivo.name}; ignorado"])

    # mês de referência = mês mais frequente das últimas assinaturas
    meses = Counter((n.data_assinatura.year, n.data_assinatura.month) for n in nts if n.data_assinatura)
    hoje = date.today()
    mes_padrao = meses.most_common(1)[0][0] if meses else (hoje.year, hoje.month)

    ligacao, divs = conferir(nts, despachos, eq)

    controle = []
    for n in nts:
        mes = mes_de(n, mes_padrao)
        obs = list(n.avisos)
        if n.data_assinatura and (n.data_assinatura.year, n.data_assinatura.month) != mes_padrao:
            obs.append(f"Última assinatura em {n.data_assinatura:%d/%m/%Y} – fora do mês de referência")
        controle.append([n.arquivo.name, "NT", n.tipo, n.rotulo, mes, len(n.projetos), "; ".join(obs) or "OK"])
    for d in despachos:
        controle.append([d.arquivo.name, "Despacho", "Despacho", f"Despacho {d.numero}",
                         MESES[d.data.month - 1] if d.data else "", len(d.valores), "; ".join(d.avisos) or "OK"])
    controle += erros

    destino = pasta_saida / f"Projetos_Avaliados_{MESES[mes_padrao[1] - 1]}_{mes_padrao[0]}.xlsx"
    r = gerar_planilha(destino, nts, despachos, ligacao, divs, eq, mes_padrao, controle)
    r.update({"arquivo": destino, "periodo": f"{MESES[mes_padrao[1] - 1]}/{mes_padrao[0]}",
              "nts": nts, "lista_despachos": despachos, "erros": erros,
              "avisos": [(n.rotulo, a) for n in nts for a in n.avisos]
                        + [(f"Despacho {d.numero}", a) for d in despachos for a in d.avisos]})
    return r


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        from Interface_Avaliados import abrir_interface
        abrir_interface()
        return 0
    if len(argv) < 3:
        print(__doc__)
        return 1
    sem_desp = "--sem-despachos" in argv
    args = [x for x in argv[1:] if x != "--sem-despachos"]
    try:
        r = processar(Path(args[0]), Path(args[1]), Path(args[2]) if len(args) > 2 else None,
                      progresso=lambda i, n, a: print(f"  [{i}/{n}] {a}"), permitir_sem_despachos=sem_desp)
    except SemDespachos as e:
        print(f"\nATENÇÃO: {e}\nPara gerar mesmo assim, acrescente --sem-despachos ao comando.")
        return 2
    except ErroDeEntrada as e:
        print(f"\nERRO: {e}")
        return 2
    print(f"\nConcluído – {r['periodo']}")
    print(f"  Avaliações: {r['avaliacoes']} NTs, {r['projetos']} projetos, R$ {fmt_real(r['valor'])}")
    print(f"  Revisões: {r['revisoes']}   Pilotos: {r['pilotos']}   Outros: {r['outros']}   Despachos: {r['despachos']}")
    print(f"  Divergências NT × Despacho: {len(r['divergencias'])}")
    for x in r["divergencias"]:
        print(f"    - {x.tipo}: {x.documento} {x.codigo} – NT {x.na_nt} | Despacho {x.no_despacho} – {x.descricao}")
    for doc, a in r["avisos"]:
        print(f"  Aviso {doc}: {a}")
    for e in r["erros"]:
        print(f"  Aviso {e[0]}: {e[-1]}")
    print(f"\nArquivo gerado: {r['arquivo']}")
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(PASTA_SCRIPT))
    sys.exit(main(sys.argv))
