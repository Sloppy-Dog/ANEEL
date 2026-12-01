# -*- coding: utf-8 -*-
"""
Consolida_Trimestre - Consolidação trimestral dos projetos Cadastrados e Finalizados.

Entrada: as seis planilhas mensais geradas por Coleta_Iniciados_Finalizados.py
(Projetos_Cadastrados_<Mes>_<Ano>.xlsx e Projetos_Finalizados_<Mes>_<Ano>.xlsx
dos três meses do trimestre). O tipo de cada arquivo é reconhecido pela aba
("Cadastrados" ou "Projetos Finalizados"), e o mês pelas datas.

Regras:
  1. Projeto repetido em mais de um mês, na mesma lista, conta uma vez só,
     no primeiro mês em que apareceu.
  2. Projeto cadastrado e finalizado no mesmo trimestre conta nas duas listas.
  3. Pendências: ficam só as que continuam sem solução no fim do trimestre,
     ou seja, sem o projeto ter entrado como finalizado em qualquer mês do
     trimestre. Se o projeto ficou pendente em mais de um mês, vale o último.

Saída: Boletim_Trimestral_<N>T_<Ano>.xlsx, com as abas Resumo, Cadastrados,
Finalizados, Por Distribuidora, Por Tipologia, Pendências e Controle.

Uso:
    python Consolida_Trimestre.py                                  -> abre a interface gráfica
    python Consolida_Trimestre.py ARQ1.xlsx ARQ2.xlsx ... ARQ6.xlsx [--saida PASTA]
    python Consolida_Trimestre.py PASTA [--saida PASTA]           -> usa as planilhas da pasta
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

ABA_CADASTRADOS = "Cadastrados"
ABA_FINALIZADOS = "Projetos Finalizados"
ABA_PENDENCIAS = "Pendências"
RE_CODIGO = r"^PE-\d{5}-\d{4}/\d{4}$"

# Colunas das planilhas mensais
M_DATA, M_DIST, M_COD, M_TIT, M_TIPO = ("Data", "Distribuidora", "Codigo do Projeto",
                                        "Titulo do Projeto", "Tipologia")
M_CUSTO, M_RCB, M_ENERGIA, M_DEMANDA = ("Custo Total", "RCB Global",
                                        "Energia Economizada MWh/Ano", "Demanda Retirada na Ponta KW")
OBRIGATORIAS = [M_DATA, M_DIST, M_COD, M_TIT, M_TIPO, M_CUSTO, M_RCB, M_ENERGIA, M_DEMANDA]

# Formatos e cores (seguem os infográficos de exemplo)
FMT_REAL = '"R$"\\ #,##0.00'
FMT_NUM = "#,##0.00"
FMT_DATA = "dd/mm/yyyy hh:mm:ss"
COR_CAD = "FF92D050"       # cabeçalho verde (Cadastrados)
COR_FIN = "FF17496B"       # cabeçalho azul (Finalizados)
COR_AZUL = "FF123B66"
AMARELO = PatternFill("solid", fgColor="FFFFFF00")
LARANJA = PatternFill("solid", fgColor="FFFFC000")
CINZA_CLARO = PatternFill("solid", fgColor="FFF2F2F2")
NEGRITO = Font(bold=True)
FINA = Side(style="thin", color="FFBFBFBF")
BORDA = Border(top=FINA, bottom=FINA, left=FINA, right=FINA)


# ------------------------------------------------------------------ leitura
def converte_data(serie: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(serie):
        return serie
    data = pd.to_datetime(serie, format="%m/%d/%Y %I:%M:%S %p", errors="coerce")
    resto = data.isna() & serie.notna()
    if resto.any():
        data[resto] = pd.to_datetime(serie[resto], errors="coerce", dayfirst=True)
    return data


def le_mensal(caminho: Path) -> dict:
    """Lê uma planilha mensal e identifica tipo (cadastrados/finalizados) e mês."""
    caminho = Path(caminho)
    if not caminho.is_file():
        raise ValueError(f"Arquivo não encontrado: {caminho}")
    try:
        abas = pd.ExcelFile(caminho).sheet_names
    except PermissionError:
        raise ValueError(f"'{caminho.name}' está aberto em outro programa. Feche-o e tente de novo.") from None
    except Exception as e:
        raise ValueError(f"Não foi possível ler '{caminho.name}': {e}") from None

    if ABA_CADASTRADOS in abas:
        tipo, aba = "Cadastrados", ABA_CADASTRADOS
    elif ABA_FINALIZADOS in abas:
        tipo, aba = "Finalizados", ABA_FINALIZADOS
    else:
        raise ValueError(f"'{caminho.name}' não parece uma planilha mensal do boletim: não tem a aba "
                         f"'{ABA_CADASTRADOS}' nem '{ABA_FINALIZADOS}'.")

    df = pd.read_excel(caminho, sheet_name=aba)
    df.columns = [str(c).strip() for c in df.columns]
    faltando = [c for c in OBRIGATORIAS if c not in df.columns]
    if faltando:
        raise ValueError(f"Na aba '{aba}' de '{caminho.name}' faltam as colunas: {', '.join(faltando)}.")
    # descarta a linha "Total Geral" e linhas vazias
    df = df[df[M_COD].astype("string").str.strip().str.match(RE_CODIGO, na=False)].copy()
    df[M_COD] = df[M_COD].astype("string").str.strip().str.upper()
    df[M_DATA] = converte_data(df[M_DATA])
    if df.empty or df[M_DATA].isna().all():
        raise ValueError(f"'{caminho.name}' não tem projetos com data válida na aba '{aba}'.")

    periodo = df[M_DATA].dropna().dt.to_period("M").mode().iloc[0]
    pend = pd.DataFrame()
    if ABA_PENDENCIAS in abas:
        pend = pd.read_excel(caminho, sheet_name=ABA_PENDENCIAS)
        if M_COD in pend.columns:
            pend[M_COD] = pend[M_COD].astype("string").str.strip().str.upper()
            pend = pend[pend[M_COD].str.match(RE_CODIGO, na=False)]
    return {"arquivo": caminho, "tipo": tipo, "periodo": periodo, "dados": df,
            "pendencias": pend}


def lista_planilhas(entradas: list[Path]) -> list[Path]:
    """Expande pastas em arquivos .xlsx (ignora temporários do Excel e boletins já gerados)."""
    arquivos: list[Path] = []
    for e in entradas:
        e = Path(e)
        if e.is_dir():
            arquivos += sorted(p for p in e.glob("*.xlsx")
                               if not p.name.startswith("~$") and
                               p.name.startswith(("Projetos_Cadastrados_", "Projetos_Finalizados_")))
        else:
            arquivos.append(e)
    unicos: dict[str, Path] = {}
    for a in arquivos:
        unicos.setdefault(str(a.resolve()), a)   # o mesmo arquivo informado duas vezes
    return list(unicos.values())


def identifica(arquivos: list[Path]) -> list[dict]:
    """Lê e valida o conjunto de planilhas mensais."""
    if not arquivos:
        raise ValueError("Nenhuma planilha mensal foi informada.")
    lidos = [le_mensal(a) for a in arquivos]

    vistos: dict[tuple, Path] = {}
    for l in lidos:
        chave = (l["tipo"], l["periodo"])
        if chave in vistos:
            raise ValueError(f"Há duas planilhas de {l['tipo']} de {nome_mes(l['periodo'])}: "
                             f"'{vistos[chave].name}' e '{l['arquivo'].name}'.")
        vistos[chave] = l["arquivo"]

    periodos = sorted({l["periodo"] for l in lidos})
    trimestres = {(p.year, p.quarter) for p in periodos}
    if len(trimestres) > 1:
        nomes = ", ".join(nome_mes(p) for p in periodos)
        raise ValueError(f"As planilhas são de trimestres diferentes ({nomes}). "
                         "Escolha só os meses de um trimestre.")
    return sorted(lidos, key=lambda l: (l["periodo"], l["tipo"]))


def nome_mes(p: pd.Period) -> str:
    return f"{MESES[p.month - 1]}/{p.year}"


def avisos_cobertura(lidos: list[dict]) -> list[str]:
    """Meses do trimestre sem uma das duas planilhas."""
    p0 = lidos[0]["periodo"]
    inicio = pd.Period(year=p0.year, month=3 * (p0.quarter - 1) + 1, freq="M")
    avisos = []
    for i in range(3):
        p = inicio + i
        for tipo in ("Cadastrados", "Finalizados"):
            if not any(l["periodo"] == p and l["tipo"] == tipo for l in lidos):
                avisos.append(f"Falta a planilha de {tipo} de {nome_mes(p)}.")
    return avisos


# ------------------------------------------------------------------ consolidação
def junta(lidos: list[dict], tipo: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Une os meses de um tipo, ordena por data e mantém a primeira ocorrência
    de cada código. Devolve (consolidado, duplicidades removidas)."""
    partes = []
    for l in lidos:
        if l["tipo"] == tipo:
            d = l["dados"].copy()
            d["Mês"] = MESES[l["periodo"].month - 1]
            d["_periodo"] = l["periodo"]
            d["_arquivo"] = l["arquivo"].name
            partes.append(d)
    if not partes:
        vazio = pd.DataFrame(columns=OBRIGATORIAS + ["Mês", "_periodo", "_arquivo"])
        return vazio, vazio
    todos = pd.concat(partes, ignore_index=True).sort_values([M_DATA, "_periodo"], kind="stable")
    dup = todos.duplicated(M_COD, keep="first")
    return todos[~dup].reset_index(drop=True), todos[dup].reset_index(drop=True)


def pendencias_abertas(lidos: list[dict], finalizados: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    partes = []
    for l in lidos:
        p = l["pendencias"]
        if not p.empty:
            p = p.copy()
            p.insert(0, "Mês", MESES[l["periodo"].month - 1])
            p["_periodo"] = l["periodo"]
            partes.append(p)
    if not partes:
        return pd.DataFrame(), 0
    todas = pd.concat(partes, ignore_index=True).sort_values("_periodo", kind="stable")
    # a mesma pendência aparece nos arquivos de Cadastrados e de Finalizados do mês
    todas = todas.drop_duplicates([M_COD, "_periodo"], keep="last")
    ultimas = todas.drop_duplicates(M_COD, keep="last")
    resolvidas = ultimas[M_COD].isin(set(finalizados[M_COD]))
    return ultimas[~resolvidas].drop(columns="_periodo").reset_index(drop=True), int(resolvidas.sum())


def agrupa(df: pd.DataFrame, chave: str) -> pd.DataFrame:
    g = df.groupby(chave, dropna=False).agg(
        Qtd=(M_COD, "count"), Custo=(M_CUSTO, "sum"),
        Energia=(M_ENERGIA, "sum"), Demanda=(M_DEMANDA, "sum")).reset_index()
    return g


def indicadores(df: pd.DataFrame) -> dict:
    custo, energia, demanda = df[M_CUSTO].sum(), df[M_ENERGIA].sum(), df[M_DEMANDA].sum()
    return {"Qtd": len(df), "Custo": custo, "Energia": energia, "Demanda": demanda,
            "R$/MWh": custo / energia if energia else None,
            "R$/kW": custo / demanda if demanda else None}


# ------------------------------------------------------------------ Excel
def cabecalho(ws, linha: int, col: int, titulos: list[str], cor: str, larguras: dict | None = None):
    fonte = Font(bold=True, color="FFFFFFFF" if cor != COR_CAD else "FF000000")
    for j, t in enumerate(titulos):
        c = ws.cell(row=linha, column=col + j, value=t)
        c.font, c.fill, c.border = fonte, PatternFill("solid", fgColor=cor), BORDA
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        if larguras and t in larguras:
            ws.column_dimensions[get_column_letter(col + j)].width = larguras[t]


def py_data(v):
    """Timestamp do pandas -> datetime do Python (o openpyxl grava como data)."""
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    return None if v is pd.NaT else v


def escreve_linha(ws, linha: int, col: int, valores: list, formatos: list | None = None, negrito=False):
    for j, v in enumerate(valores):
        if v is pd.NA or v is pd.NaT or (isinstance(v, float) and pd.isna(v)):
            v = None
        c = ws.cell(row=linha, column=col + j, value=v)
        c.border = BORDA
        if formatos and formatos[j]:
            c.number_format = formatos[j]
        if negrito:
            c.font = NEGRITO


def titulo_aba(ws, texto: str, sub: str | None = None) -> int:
    ws.cell(row=1, column=1, value=texto).font = Font(bold=True, size=14, color=COR_AZUL)
    if sub:
        ws.cell(row=2, column=1, value=sub).font = Font(italic=True, color="FF5B6573")
    return 4


def aba_cadastrados(wb, cad: pd.DataFrame) -> None:
    ws = wb.create_sheet("Cadastrados")
    cols = ["Data", "Mês", "Código do Projeto", "Agente", "Titulo do Projeto", "Tipologia",
            "Investimento Previsto", "RCB Global", "Energia Economizada MWh/Ano",
            "Demanda Retirada na Ponta KW", "R$/MWh.ano"]
    larg = {"Data": 20, "Mês": 11, "Código do Projeto": 20, "Agente": 18, "Titulo do Projeto": 70,
            "Tipologia": 24, "Investimento Previsto": 20, "RCB Global": 11,
            "Energia Economizada MWh/Ano": 17, "Demanda Retirada na Ponta KW": 17, "R$/MWh.ano": 18}
    cabecalho(ws, 1, 1, cols, COR_CAD, larg)
    fmts = [FMT_DATA, None, None, None, None, None, FMT_REAL, FMT_NUM, FMT_NUM, FMT_NUM, FMT_REAL]
    origem = [M_DATA, "Mês", M_COD, M_DIST, M_TIT, M_TIPO, M_CUSTO, M_RCB, M_ENERGIA, M_DEMANDA]
    for i, r in enumerate(cad[origem].itertuples(index=False, name=None), start=2):
        escreve_linha(ws, i, 1, [py_data(r[0]), *r[1:], f'=IFERROR(G{i}/I{i},"")'], fmts)
    fim = len(cad) + 1
    linha = fim + 2
    soma = ws.cell(row=linha, column=6, value="SOMA")
    for col in (7, 9, 10):
        L = get_column_letter(col)
        c = ws.cell(row=linha, column=col, value=f"=SUM({L}2:{L}{fim})")
        c.number_format = FMT_REAL if col == 7 else FMT_NUM
    for col in (6, 7, 9, 10):
        ws.cell(row=linha, column=col).font = NEGRITO
        ws.cell(row=linha, column=col).fill = AMARELO
    soma.alignment = Alignment(horizontal="right")
    bloco_custo_agregado(ws, linha + 2, 6, f"G{linha}", f"I{linha}", f"J{linha}")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{fim}"


def aba_finalizados(wb, fin: pd.DataFrame) -> None:
    ws = wb.create_sheet("Finalizados")
    cols = ["Data", "Mês", "Código do Projeto", "Agente", "Título do Projeto", "Tipologia",
            "Energia Economizada (MWh/ano)", "Demanda Retirada na Ponta (kW)", "Custo Total (R$)",
            "RCB Global"]
    larg = {"Data": 20, "Mês": 11, "Código do Projeto": 20, "Agente": 18, "Título do Projeto": 65,
            "Tipologia": 24, "Energia Economizada (MWh/ano)": 17,
            "Demanda Retirada na Ponta (kW)": 17, "Custo Total (R$)": 20, "RCB Global": 11}
    cabecalho(ws, 1, 1, cols, COR_FIN, larg)
    fmts = [FMT_DATA, None, None, None, None, None, FMT_NUM, FMT_NUM, FMT_REAL, FMT_NUM]
    origem = [M_DATA, "Mês", M_COD, M_DIST, M_TIT, M_TIPO, M_ENERGIA, M_DEMANDA, M_CUSTO, M_RCB]
    for i, r in enumerate(fin[origem].itertuples(index=False, name=None), start=2):
        escreve_linha(ws, i, 1, [py_data(r[0]), *r[1:]], fmts)
    fim = len(fin) + 1
    linha = fim + 2
    ws.cell(row=linha, column=6, value="SOMA").alignment = Alignment(horizontal="right")
    for col in (7, 8, 9):
        L = get_column_letter(col)
        c = ws.cell(row=linha, column=col, value=f"=SUM({L}2:{L}{fim})")
        c.number_format = FMT_REAL if col == 9 else FMT_NUM
    for col in (6, 7, 8, 9):
        ws.cell(row=linha, column=col).font = NEGRITO
        ws.cell(row=linha, column=col).fill = AMARELO
    bloco_custo_agregado(ws, linha + 2, 6, f"I{linha}", f"G{linha}", f"H{linha}")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{fim}"


def bloco_custo_agregado(ws, linha: int, col: int, ref_custo: str, ref_energia: str, ref_demanda: str):
    """Bloco igual ao do infográfico: custo agregado R$/MWh e R$/kW, total investido e energia."""
    rot = [("Total Investido", f"={ref_custo}", FMT_REAL, AMARELO),
           ("Energia Economizada (MWh/ano)", f"={ref_energia}", FMT_NUM, None),
           ("Demanda Retirada na Ponta (kW)", f"={ref_demanda}", FMT_NUM, None),
           ("Custo Agregado (R$/MWh)", f'=IFERROR({ref_custo}/{ref_energia},"")', FMT_REAL, LARANJA),
           ("Custo Agregado (R$/kW)", f'=IFERROR({ref_custo}/{ref_demanda},"")', FMT_REAL, LARANJA)]
    for k, (txt, form, fmt, cor) in enumerate(rot):
        a = ws.cell(row=linha + k, column=col, value=txt)
        b = ws.cell(row=linha + k, column=col + 1, value=form)
        a.font = b.font = NEGRITO
        b.number_format = fmt
        if cor:
            a.fill = b.fill = cor


def tabela_grupo(ws, linha: int, col: int, titulo: str, g: pd.DataFrame, chave_nome: str,
                 cor: str, rotulo_custo: str, ordem_desc: bool) -> int:
    ws.cell(row=linha, column=col, value=titulo).font = Font(bold=True, size=12, color=COR_AZUL)
    linha += 1
    cols = [chave_nome, "Qtd. de Projetos", rotulo_custo, "Energia Economizada (MWh/ano)",
            "Demanda Retirada na Ponta (kW)", "R$/MWh"]
    cabecalho(ws, linha, col, cols, cor)
    if ordem_desc:
        g = g.sort_values(["Qtd", "Custo"], ascending=[False, False])
    else:
        g = g.sort_values(g.columns[0], key=lambda s: s.astype(str).str.lower())
    fmts = [None, "0", FMT_REAL, FMT_NUM, FMT_NUM, FMT_REAL]
    for chave, qtd, custo, energia, demanda in g[[g.columns[0], "Qtd", "Custo", "Energia",
                                                  "Demanda"]].itertuples(index=False, name=None):
        linha += 1
        escreve_linha(ws, linha, col, [chave, qtd, custo, energia, demanda,
                                       custo / energia if energia else None], fmts)
    linha += 1
    t = indicadores_de_grupo(g)
    escreve_linha(ws, linha, col, ["Total Geral", t["Qtd"], t["Custo"], t["Energia"], t["Demanda"],
                                   t["R$/MWh"]], fmts, negrito=True)
    for j in range(len(cols)):
        ws.cell(row=linha, column=col + j).fill = CINZA_CLARO
    return linha + 3


def indicadores_de_grupo(g: pd.DataFrame) -> dict:
    custo, energia, demanda = g["Custo"].sum(), g["Energia"].sum(), g["Demanda"].sum()
    return {"Qtd": int(g["Qtd"].sum()), "Custo": custo, "Energia": energia, "Demanda": demanda,
            "R$/MWh": custo / energia if energia else None}


def aba_grupos(wb, nome: str, cad: pd.DataFrame, fin: pd.DataFrame, chave: str, chave_nome: str,
               ordem_desc: bool) -> None:
    ws = wb.create_sheet(nome)
    linha = titulo_aba(ws, f"{nome}", "Cada projeto conta uma vez por lista no trimestre.")
    linha = tabela_grupo(ws, linha, 1, "Projetos Cadastrados", agrupa(cad, chave), chave_nome,
                         COR_CAD, "Investimento Previsto (R$)", ordem_desc)
    tabela_grupo(ws, linha, 1, "Projetos Finalizados", agrupa(fin, chave), chave_nome,
                 COR_FIN, "Custo Total (R$)", ordem_desc)
    for L, w in zip("ABCDEF", (26, 12, 22, 18, 18, 16)):
        ws.column_dimensions[L].width = w


def aba_pendencias(wb, pend: pd.DataFrame) -> None:
    ws = wb.create_sheet("Pendências")
    linha = titulo_aba(ws, "Pendências não resolvidas no trimestre",
                       "Enviaram relatório final, mas continuam \"Em execução\" e não entraram como "
                       "finalizados em nenhum mês do trimestre.")
    if pend.empty:
        ws.cell(row=linha, column=1, value="Nenhuma pendência em aberto.").font = Font(italic=True)
        ws.column_dimensions["A"].width = 40
        return
    cols = list(pend.columns)
    larg = {"Mês": 11, "Distribuidora": 16, "Codigo do Projeto": 20, "Titulo do Projeto": 50,
            "Tipologia": 20, "Status": 14, "Executado": 10, "Último envio no mês": 19,
            "Arquivos exigidos": 10, "Enviados no mês": 10, "Arquivos enviados": 55,
            "Arquivos faltantes no mês": 45, "Nova versão da proposta no mês": 14}
    cabecalho(ws, linha, 1, cols, COR_AZUL, larg)
    fmts = [FMT_DATA if c == "Último envio no mês" else None for c in cols]
    for r in pend.itertuples(index=False, name=None):
        linha += 1
        escreve_linha(ws, linha, 1, [py_data(v) for v in r], fmts)
    ws.freeze_panes = ws.cell(row=5, column=1)


def aba_resumo(wb, trimestre: str, meses: list[pd.Period], cad, fin, pend, avisos) -> None:
    ws = wb.create_sheet("Resumo", 0)
    linha = titulo_aba(ws, f"Boletim Trimestral – {trimestre}",
                       "Programa de Eficiência Energética – projetos cadastrados e finalizados no OPEE")
    cab = ["Indicador"] + [MESES[p.month - 1] for p in meses] + ["Trimestre"]
    for nome, df, cor, rot in (("Projetos Cadastrados", cad, COR_CAD, "Investimento previsto (R$)"),
                               ("Projetos Finalizados", fin, COR_FIN, "Custo total (R$)")):
        ws.cell(row=linha, column=1, value=nome).font = Font(bold=True, size=12, color=COR_AZUL)
        linha += 1
        cabecalho(ws, linha, 1, cab, cor)
        ind = [indicadores(df[df["_periodo"] == p]) for p in meses] + [indicadores(df)]
        for chave, texto, fmt in (("Qtd", "Quantidade de projetos", "0"), ("Custo", rot, FMT_REAL),
                                  ("Energia", "Energia economizada (MWh/ano)", FMT_NUM),
                                  ("Demanda", "Demanda retirada na ponta (kW)", FMT_NUM),
                                  ("R$/MWh", "Custo agregado (R$/MWh)", FMT_REAL),
                                  ("R$/kW", "Custo agregado (R$/kW)", FMT_REAL)):
            linha += 1
            escreve_linha(ws, linha, 1, [texto] + [i[chave] for i in ind],
                          [None] + [fmt] * len(ind))
            ws.cell(row=linha, column=len(cab)).font = NEGRITO
        linha += 3
    ws.cell(row=linha, column=1, value="Pendências não resolvidas no fim do trimestre").font = NEGRITO
    ws.cell(row=linha, column=2, value=len(pend)).font = NEGRITO
    linha += 2
    ws.cell(row=linha, column=1, value="Regras").font = Font(bold=True, color=COR_AZUL)
    for txt in ("Projeto repetido em mais de um mês, na mesma lista, conta uma vez, no primeiro mês.",
                "Projeto cadastrado e finalizado no mesmo trimestre conta nas duas listas.",
                "Pendência resolvida (projeto finalizado em algum mês do trimestre) sai da lista.",
                "Custo agregado = soma do custo / soma da energia (ou da demanda)."):
        linha += 1
        ws.cell(row=linha, column=1, value=f"•  {txt}")
    if avisos:
        linha += 2
        ws.cell(row=linha, column=1, value="Atenção").font = Font(bold=True, color="FFB3261E")
        for a in avisos:
            linha += 1
            ws.cell(row=linha, column=1, value=f"•  {a}").font = Font(color="FFB3261E")
    ws.column_dimensions["A"].width = 44
    for j in range(2, len(cab) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 20


def aba_controle(wb, lidos, dup_cad, dup_fin, n_resolvidas) -> None:
    ws = wb.create_sheet("Controle")
    linha = titulo_aba(ws, "Controle da consolidação")
    cabecalho(ws, linha, 1, ["Arquivo de entrada", "Tipo", "Mês", "Projetos"], COR_AZUL)
    for l in lidos:
        linha += 1
        escreve_linha(ws, linha, 1, [l["arquivo"].name, l["tipo"], nome_mes(l["periodo"]), len(l["dados"])])
    linha += 3
    ws.cell(row=linha, column=1, value=f"Pendências resolvidas no trimestre: {n_resolvidas}").font = NEGRITO
    linha += 2
    ws.cell(row=linha, column=1, value="Duplicidades removidas (projeto já contado em mês anterior)"
            ).font = Font(bold=True, color=COR_AZUL)
    linha += 1
    cabecalho(ws, linha, 1, ["Lista", "Código do Projeto", "Mês removido", "Distribuidora"], COR_AZUL)
    total = 0
    for nome, d in (("Cadastrados", dup_cad), ("Finalizados", dup_fin)):
        for cod, mes, dist in d[[M_COD, "Mês", M_DIST]].itertuples(index=False, name=None):
            linha += 1
            total += 1
            escreve_linha(ws, linha, 1, [nome, cod, mes, dist])
    if not total:
        linha += 1
        ws.cell(row=linha, column=1, value="Nenhuma.").font = Font(italic=True)
    for L, w in zip("ABCD", (48, 20, 16, 20)):
        ws.column_dimensions[L].width = w


# ------------------------------------------------------------------ processamento
def processar(entradas: list[Path], saida: Path | None = None) -> dict:
    from openpyxl import Workbook

    arquivos = lista_planilhas([Path(e) for e in entradas])
    lidos = identifica(arquivos)
    avisos = avisos_cobertura(lidos)

    cad, dup_cad = junta(lidos, "Cadastrados")
    fin, dup_fin = junta(lidos, "Finalizados")
    pend, n_resolvidas = pendencias_abertas(lidos, fin)

    p0 = lidos[0]["periodo"]
    inicio = pd.Period(year=p0.year, month=3 * (p0.quarter - 1) + 1, freq="M")
    meses = [inicio + i for i in range(3)]
    trimestre = (f"{p0.quarter}º Trimestre de {p0.year} "
                 f"({MESES[meses[0].month - 1]} a {MESES[meses[-1].month - 1]})")

    saida = Path(saida) if saida else arquivos[0].parent
    saida.mkdir(parents=True, exist_ok=True)
    destino = saida / f"Boletim_Trimestral_{p0.quarter}T_{p0.year}.xlsx"
    try:
        if destino.exists():
            destino.open("a").close()
    except PermissionError:
        raise ValueError(f"O arquivo '{destino.name}' está aberto em outro programa (Excel?). "
                         "Feche-o e tente de novo.") from None

    wb = Workbook()
    wb.remove(wb.active)
    aba_resumo(wb, trimestre, meses, cad, fin, pend, avisos)
    aba_cadastrados(wb, cad)
    aba_finalizados(wb, fin)
    aba_grupos(wb, "Por Distribuidora", cad, fin, M_DIST, "Agente", ordem_desc=True)
    aba_grupos(wb, "Por Tipologia", cad, fin, M_TIPO, "Tipologia", ordem_desc=False)
    aba_pendencias(wb, pend)
    aba_controle(wb, lidos, dup_cad, dup_fin, n_resolvidas)
    wb.save(destino)

    return {"trimestre": trimestre, "arquivo": destino, "avisos": avisos,
            "entradas": [(l["arquivo"].name, l["tipo"], nome_mes(l["periodo"]), len(l["dados"]))
                         for l in lidos],
            "cadastrados": indicadores(cad), "finalizados": indicadores(fin),
            "por_mes": {nome_mes(p): (int((cad["_periodo"] == p).sum()), int((fin["_periodo"] == p).sum()))
                        for p in meses},
            "duplicidades": len(dup_cad) + len(dup_fin), "pendencias": len(pend),
            "pendencias_resolvidas": n_resolvidas}


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Consolidação trimestral do boletim (OPEE). "
                                            "Sem argumentos, abre a interface gráfica.")
    p.add_argument("entradas", nargs="*", type=Path,
                   help="Planilhas mensais (.xlsx) ou uma pasta que as contenha")
    p.add_argument("--saida", type=Path, help="Pasta de saída (padrão: pasta da primeira planilha)")
    a = p.parse_args(argv)

    if not a.entradas:
        from Interface_Trimestre import abrir_interface
        abrir_interface()
        return 0
    try:
        r = processar(a.entradas, a.saida)
    except ValueError as e:
        raise SystemExit(f"Erro: {e}")

    print(r["trimestre"])
    for nome, tipo, mes, n in r["entradas"]:
        print(f"  {mes:<15} {tipo:<12} {n:>4}  {nome}")
    for mes, (c, f) in r["por_mes"].items():
        print(f"  {mes:<15} cadastrados {c:>4}   finalizados {f:>4}")
    print(f"Cadastrados no trimestre: {r['cadastrados']['Qtd']}")
    print(f"Finalizados no trimestre: {r['finalizados']['Qtd']}")
    print(f"Duplicidades removidas: {r['duplicidades']}")
    print(f"Pendências em aberto: {r['pendencias']} (resolvidas: {r['pendencias_resolvidas']})")
    for av in r["avisos"]:
        print(f"Atenção: {av}")
    print(f"\nArquivo gerado:\n  {r['arquivo']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
