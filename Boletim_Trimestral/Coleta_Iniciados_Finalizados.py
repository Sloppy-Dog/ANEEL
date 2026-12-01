# -*- coding: utf-8 -*-
"""
Coleta_Iniciados_Finalizados - Projetos iniciados e finalizados no mês (OPEE).

Entradas:
  1. Log de Inclusão do mês (.xlsx) - colunas Data, Código do Projeto, ..., Ação
  2. Relatório por Empresa do OPEE (.xlsx) - cadastro geral de projetos

Passos:
  1. Descarta do log os registros sem código de projeto (Chamadas Públicas,
     anexos, tipologias elegíveis etc.).
  2. Mescla o log com o Relatório por Empresa pelo código do projeto,
     mantendo Data e Ação do log e os demais campos do relatório.
  3. Classifica pelo nome do arquivo informado na coluna Ação e pelo Status
     do projeto no Relatório por Empresa:
       - Iniciados (cadastrados): contém "_PROJETO_" e Status "Em execução"
       - Finalizados: contém "_RELATORIOFINAL" e Status
         "Aguardando definição de avaliadores"
     O Status separa os projetos que, no mesmo mês, enviaram nova versão do
     arquivo de projeto e também o relatório final.
  4. Elimina duplicidades pelo código do projeto (fica a primeira ocorrência,
     na ordem do log).

Saídas (na pasta escolhida, padrão: a pasta do Log):
  - Projetos_Cadastrados_<Mes>_<Ano>.xlsx
  - Projetos_Finalizados_<Mes>_<Ano>.xlsx
Cada arquivo tem as abas: Projetos Mesclados, Resumo e a lista do tipo.

Uso:
    python Coleta_Iniciados_Finalizados.py                       -> janelas para escolher os arquivos
    python Coleta_Iniciados_Finalizados.py LOG.xlsx RELATORIO.xlsx
    python Coleta_Iniciados_Finalizados.py LOG.xlsx RELATORIO.xlsx --saida PASTA
"""
from __future__ import annotations

import argparse
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PADRAO_INICIADO = "_PROJETO_"
PADRAO_FINALIZADO = "_RELATORIOFINAL"
STATUS_INICIADO = "Em execução"
STATUS_FINALIZADO = "Aguardando definição de avaliadores"

MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

# Colunas de origem
LOG_DATA, LOG_CODIGO, LOG_ACAO = "Data", "Código do Projeto", "Ação"
REL_CODIGO = "Codigo do Projeto"

# Colunas da saída
COL_ACAO = "Ação (Log Inclusão)"
COLUNAS = ["Data", "Distribuidora", "Codigo do Projeto", "Titulo do Projeto",
           "Tipologia", "Custo Total", "RCB Global", "Energia Economizada MWh/Ano",
           "Demanda Retirada na Ponta KW", "Status", "Executado", COL_ACAO]
COLS_NUMERICAS = {"Custo Total", "RCB Global", "Energia Economizada MWh/Ano",
                  "Demanda Retirada na Ponta KW"}
LARGURAS = {"Data": 19, "Distribuidora": 18, "Codigo do Projeto": 23,
            "Titulo do Projeto": 52, "Tipologia": 21, "Custo Total": 17,
            "RCB Global": 12, "Energia Economizada MWh/Ano": 20,
            "Demanda Retirada na Ponta KW": 23, "Status": 34, "Executado": 11,
            COL_ACAO: 95}

COR_CABECALHO = "FF123B66"


def normaliza_codigo(serie: pd.Series) -> pd.Series:
    return serie.astype("string").str.strip().str.upper()


def le_planilha(caminho: Path, obrigatorias: list[str]) -> pd.DataFrame:
    df = pd.read_excel(caminho)
    df.columns = [str(c).strip() for c in df.columns]
    faltando = [c for c in obrigatorias if c not in df.columns]
    if faltando:
        raise SystemExit(f"Erro: em '{caminho.name}' faltam as colunas: {', '.join(faltando)}")
    return df


def converte_data(serie: pd.Series) -> pd.Series:
    """Datas do log vêm como texto no padrão americano (10/1/2026 10:23:59 AM)."""
    if pd.api.types.is_datetime64_any_dtype(serie):
        return serie
    data = pd.to_datetime(serie, format="%m/%d/%Y %I:%M:%S %p", errors="coerce")
    resto = data.isna() & serie.notna()
    if resto.any():
        data[resto] = pd.to_datetime(serie[resto], errors="coerce")
    return data


def mescla(log: pd.DataFrame, rel: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    log = log.copy()
    rel = rel.copy()
    log["_cod"] = normaliza_codigo(log[LOG_CODIGO])
    rel["_cod"] = normaliza_codigo(rel[REL_CODIGO])
    rel = rel.drop_duplicates("_cod")

    log_validos = log[log["_cod"].notna() & (log["_cod"] != "")]
    m = log_validos[["_cod", LOG_DATA, LOG_ACAO]].merge(rel, on="_cod", how="inner")

    m["Data"] = converte_data(m[LOG_DATA])
    m[COL_ACAO] = m[LOG_ACAO].astype("string").str.strip()
    if "Executado" in m.columns:
        m["Executado"] = m["Executado"].map({True: "Sim", False: "Não"}).fillna(m["Executado"])
    for c in COLUNAS:
        if c not in m.columns:
            m[c] = pd.NA
    m = m[COLUNAS + ["_cod"]]

    resumo = {
        "Registros no Log de Inclusão": len(log),
        "Registros do Log sem código de projeto (descartados)": len(log) - len(log_validos),
        "Projetos no Relatório por Empresa": len(rel),
        "Códigos distintos coincidentes": m["_cod"].nunique(),
        "Linhas resultantes da mesclagem": len(m),
        "Registros do Log sem correspondência": len(log) - len(m),
    }
    return m, resumo


def simplifica(texto) -> str:
    """Minúsculas, sem acentos e sem espaços extras (para comparar Status)."""
    if pd.isna(texto):
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    return " ".join("".join(c for c in t if not unicodedata.combining(c)).lower().split())


def classifica(m: pd.DataFrame, padrao: str, status: str) -> pd.DataFrame:
    tem_arquivo = m[COL_ACAO].fillna("").str.upper().str.contains(padrao, regex=False)
    tem_status = m["Status"].map(simplifica) == simplifica(status)
    return m[tem_arquivo & tem_status].drop_duplicates("_cod")


def descobre_periodo(m: pd.DataFrame, log_path: Path) -> tuple[str, int]:
    datas = m["Data"].dropna()
    if not datas.empty:
        mais_comum = datas.dt.to_period("M").mode().iloc[0]
        return MESES[mais_comum.month - 1], mais_comum.year
    return log_path.stem, 0


# ------------------------------------------------------------------ Excel
def formata_tabela(ws, colunas: list[str], n_linhas: int, linha_cab: int = 1) -> None:
    fonte = Font(bold=True, color="FFFFFFFF")
    fundo = PatternFill("solid", fgColor=COR_CABECALHO)
    for j, nome in enumerate(colunas, start=1):
        cel = ws.cell(row=linha_cab, column=j)
        cel.font, cel.fill = fonte, fundo
        cel.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = LARGURAS.get(nome, 15)
        fmt = ("#,##0.00" if nome in COLS_NUMERICAS
               else "dd/mm/yyyy hh:mm:ss" if nome == "Data" else None)
        if fmt:
            for i in range(linha_cab + 1, linha_cab + n_linhas + 1):
                ws.cell(row=i, column=j).number_format = fmt
    ws.freeze_panes = ws.cell(row=linha_cab + 1, column=1)


def escreve_arquivo(destino: Path, mesclado: pd.DataFrame, resumo: dict,
                    lista: pd.DataFrame, aba_lista: str, titulo: str, padrao: str,
                    status: str) -> None:
    mesclado = mesclado[COLUNAS]
    lista = lista[COLUNAS]
    with pd.ExcelWriter(destino, engine="openpyxl") as xw:
        mesclado.to_excel(xw, sheet_name="Projetos Mesclados", index=False)
        formata_tabela(xw.sheets["Projetos Mesclados"], COLUNAS, len(mesclado))

        linhas = list(resumo.items()) + [
            (f"{titulo} (códigos distintos)", len(lista)),
            ("Critério de mescla", "Igualdade exata do código após remoção de espaços e padronização de maiúsculas"),
            ("Critério de classificação", f'Nome do arquivo na coluna Ação contém "{padrao}" e Status = "{status}"'),
            ("Duplicidades", "Na aba Projetos Mesclados cada ação é preservada; "
                             f"na aba {aba_lista} fica a primeira ocorrência de cada código"),
        ]
        pd.DataFrame(linhas, columns=["Indicador", "Quantidade"]).to_excel(
            xw, sheet_name="Resumo", index=False)
        ws = xw.sheets["Resumo"]
        for cel in ws[1]:
            cel.font = Font(bold=True, color="FFFFFFFF")
            cel.fill = PatternFill("solid", fgColor=COR_CABECALHO)
        ws.column_dimensions["A"].width = 52
        ws.column_dimensions["B"].width = 95

        lista.to_excel(xw, sheet_name=aba_lista, index=False)
        ws = xw.sheets[aba_lista]
        formata_tabela(ws, COLUNAS, len(lista))
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUNAS))}{len(lista) + 1}"
        total = ws.cell(row=len(lista) + 3, column=2, value="Total Geral")
        total.font = Font(bold=True)
        ws.cell(row=len(lista) + 3, column=3, value=len(lista)).font = Font(bold=True)


# ------------------------------------------------------------------ Entrada
def escolhe_arquivos() -> tuple[Path, Path]:
    import tkinter as tk
    from tkinter import filedialog
    raiz = tk.Tk()
    raiz.withdraw()
    tipos = [("Planilhas Excel", "*.xlsx")]
    log = filedialog.askopenfilename(title="Selecione o LOG DE INCLUSÃO do mês", filetypes=tipos)
    if not log:
        raise SystemExit("Nenhum arquivo de log selecionado.")
    rel = filedialog.askopenfilename(title="Selecione o RELATÓRIO POR EMPRESA (OPEE)", filetypes=tipos,
                                     initialdir=str(Path(log).parent))
    if not rel:
        raise SystemExit("Nenhum Relatório por Empresa selecionado.")
    raiz.destroy()
    return Path(log), Path(rel)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Projetos iniciados e finalizados no mês (OPEE).")
    p.add_argument("log", nargs="?", type=Path, help="Log de Inclusão do mês (.xlsx)")
    p.add_argument("relatorio", nargs="?", type=Path, help="Relatório por Empresa (.xlsx)")
    p.add_argument("--saida", type=Path, help="Pasta de saída (padrão: pasta do Log)")
    a = p.parse_args(argv)

    if a.log and a.relatorio:
        log_path, rel_path = a.log, a.relatorio
    elif a.log or a.relatorio:
        p.error("informe os dois arquivos (log e relatório) ou nenhum")
    else:
        log_path, rel_path = escolhe_arquivos()

    log = le_planilha(log_path, [LOG_DATA, LOG_CODIGO, LOG_ACAO])
    rel = le_planilha(rel_path, [REL_CODIGO])
    mesclado, resumo = mescla(log, rel)

    iniciados = classifica(mesclado, PADRAO_INICIADO, STATUS_INICIADO)
    finalizados = classifica(mesclado, PADRAO_FINALIZADO, STATUS_FINALIZADO)

    mes, ano = descobre_periodo(mesclado, log_path)
    sufixo = f"{mes}_{ano}" if ano else mes
    saida = a.saida or log_path.parent
    saida.mkdir(parents=True, exist_ok=True)

    arq_ini = saida / f"Projetos_Cadastrados_{sufixo}.xlsx"
    arq_fin = saida / f"Projetos_Finalizados_{sufixo}.xlsx"
    escreve_arquivo(arq_ini, mesclado, resumo, iniciados, "Cadastrados",
                    "Projetos iniciados", PADRAO_INICIADO, STATUS_INICIADO)
    escreve_arquivo(arq_fin, mesclado, resumo, finalizados, "Projetos Finalizados",
                    "Projetos finalizados", PADRAO_FINALIZADO, STATUS_FINALIZADO)

    for k, v in resumo.items():
        print(f"{k}: {v}")
    print(f"Projetos iniciados (cadastrados): {len(iniciados)}")
    print(f"Projetos finalizados: {len(finalizados)}")
    ambos = set(iniciados["_cod"]) & set(finalizados["_cod"])
    if ambos:
        print(f"Projetos nas duas listas: {len(ambos)}")
    print(f"\nArquivos gerados:\n  {arq_ini}\n  {arq_fin}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
