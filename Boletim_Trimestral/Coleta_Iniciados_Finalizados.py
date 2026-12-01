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
     Projeto que enviou "_PROJETO_" e "_RELATORIOFINAL" no mesmo mês não conta
     como cadastrado: o arquivo de projeto é só uma nova versão.
  4. Elimina duplicidades pelo código do projeto (fica a primeira ocorrência,
     na ordem do log).
  5. Pendências: projetos que enviaram "_RELATORIOFINAL" no mês mas continuam
     "Em execução" (o usuário não alterou o status). A aba mostra quais
     arquivos do relatório final foram enviados no mês e quais faltaram
     (5 arquivos; 4 para Educacional e Gestão Energética Municipal, sem M&V).
     Arquivos enviados em meses anteriores não aparecem no log do mês.

Saídas (na pasta escolhida, padrão: a pasta do Log):
  - Projetos_Cadastrados_<Mes>_<Ano>.xlsx
  - Projetos_Finalizados_<Mes>_<Ano>.xlsx
Cada arquivo tem as abas: Projetos Mesclados, Resumo, a lista do tipo e Pendências.

Uso:
    python Coleta_Iniciados_Finalizados.py                       -> abre a interface gráfica
    python Coleta_Iniciados_Finalizados.py LOG.xlsx RELATORIO.xlsx
    python Coleta_Iniciados_Finalizados.py LOG.xlsx RELATORIO.xlsx --saida PASTA
"""
from __future__ import annotations

import argparse
import re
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

# Arquivos do relatório final (tipo no nome do arquivo + extensão)
DOCS_RELATORIO_FINAL = ["RELATORIOFINALPROJETO.xml", "RELATORIOFINALPROJETO.pdf",
                        "RELATORIOAUDITORIAPROJETO.xml", "RELATORIOAUDITORIAPROJETO.pdf",
                        "RELATORIOMEV.pdf"]
DOC_MEV = "RELATORIOMEV.pdf"
TIPOLOGIAS_SEM_MEV = {"educacional", "gestao energetica municipal"}
RE_ARQUIVO = re.compile(r"Nome_Arquivo:\s*APLPEE\d+_([A-Z]+)_\d+_S\d+\.(\w+)", re.I)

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

COLUNAS_PENDENCIAS = ["Distribuidora", "Codigo do Projeto", "Titulo do Projeto", "Tipologia",
                      "Status", "Executado", "Último envio no mês", "Arquivos exigidos",
                      "Enviados no mês", "Arquivos enviados", "Arquivos faltantes no mês",
                      "Nova versão da proposta no mês"]
LARGURAS.update({"Último envio no mês": 19, "Arquivos exigidos": 11, "Enviados no mês": 11,
                 "Arquivos enviados": 60, "Arquivos faltantes no mês": 45,
                 "Nova versão da proposta no mês": 16})

COR_CABECALHO = "FF123B66"


def normaliza_codigo(serie: pd.Series) -> pd.Series:
    return serie.astype("string").str.strip().str.upper()


def le_planilha(caminho: Path, obrigatorias: list[str]) -> pd.DataFrame:
    if not caminho.is_file():
        raise ValueError(f"Arquivo não encontrado: {caminho}")
    try:
        df = pd.read_excel(caminho)
    except PermissionError:
        raise ValueError(f"'{caminho.name}' está aberto em outro programa. Feche-o e tente de novo.") from None
    except Exception as e:
        raise ValueError(f"Não foi possível ler '{caminho.name}': {e}") from None
    df.columns = [str(c).strip() for c in df.columns]
    faltando = [c for c in obrigatorias if c not in df.columns]
    if faltando:
        raise ValueError(f"Em '{caminho.name}' faltam as colunas: {', '.join(faltando)}. "
                         "Confira se escolheu o arquivo certo.")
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


def tem_arquivo(m: pd.DataFrame, padrao: str) -> pd.Series:
    return m[COL_ACAO].fillna("").str.upper().str.contains(padrao, regex=False)


def tem_status(m: pd.DataFrame, status: str) -> pd.Series:
    return m["Status"].map(simplifica) == simplifica(status)


def classifica(m: pd.DataFrame, padrao: str, status: str,
               excluir: set | None = None) -> pd.DataFrame:
    sel = m[tem_arquivo(m, padrao) & tem_status(m, status)]
    if excluir:
        sel = sel[~sel["_cod"].isin(excluir)]
    return sel.drop_duplicates("_cod")


def documento(acao) -> str | None:
    """'...Nome_Arquivo:APLPEE00405_RELATORIOMEV_0147_S01.pdf...' -> 'RELATORIOMEV.pdf'"""
    r = RE_ARQUIVO.search(str(acao)) if pd.notna(acao) else None
    return f"{r.group(1).upper()}.{r.group(2).lower()}" if r else None


def pendencias(m: pd.DataFrame) -> pd.DataFrame:
    """Enviaram relatório final no mês, mas o Status continua 'Em execução'."""
    codigos = m.loc[tem_arquivo(m, PADRAO_FINALIZADO) & tem_status(m, STATUS_INICIADO), "_cod"].unique()
    linhas = []
    for cod in codigos:
        g = m[m["_cod"] == cod]
        p = g.iloc[0]
        exigidos = list(DOCS_RELATORIO_FINAL)
        if simplifica(p["Tipologia"]) in TIPOLOGIAS_SEM_MEV:
            exigidos.remove(DOC_MEV)
        enviados = set(g[COL_ACAO].map(documento).dropna())
        ok = [d for d in exigidos if d in enviados]
        falta = [d for d in exigidos if d not in enviados]
        linhas.append({
            "Distribuidora": p["Distribuidora"], "Codigo do Projeto": p["Codigo do Projeto"],
            "Titulo do Projeto": p["Titulo do Projeto"], "Tipologia": p["Tipologia"],
            "Status": p["Status"], "Executado": p["Executado"],
            "Último envio no mês": g["Data"].max(),
            "Arquivos exigidos": len(exigidos), "Enviados no mês": len(ok),
            "Arquivos enviados": ", ".join(ok), "Arquivos faltantes no mês": ", ".join(falta),
            "Nova versão da proposta no mês": "Sim" if tem_arquivo(g, PADRAO_INICIADO).any() else "Não",
        })
    return pd.DataFrame(linhas, columns=COLUNAS_PENDENCIAS)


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
               else "dd/mm/yyyy hh:mm:ss" if nome in ("Data", "Último envio no mês") else None)
        if fmt:
            for i in range(linha_cab + 1, linha_cab + n_linhas + 1):
                ws.cell(row=i, column=j).number_format = fmt
    ws.freeze_panes = ws.cell(row=linha_cab + 1, column=1)


def escreve_arquivo(destino: Path, mesclado: pd.DataFrame, resumo: dict,
                    lista: pd.DataFrame, aba_lista: str, titulo: str, criterio: str,
                    pend: pd.DataFrame) -> None:
    mesclado = mesclado[COLUNAS]
    lista = lista[COLUNAS]
    with pd.ExcelWriter(destino, engine="openpyxl") as xw:
        mesclado.to_excel(xw, sheet_name="Projetos Mesclados", index=False)
        formata_tabela(xw.sheets["Projetos Mesclados"], COLUNAS, len(mesclado))

        linhas = list(resumo.items()) + [
            (f"{titulo} (códigos distintos)", len(lista)),
            ("Pendências (relatório final enviado, Status ainda Em execução)", len(pend)),
            ("Critério de mescla", "Igualdade exata do código após remoção de espaços e padronização de maiúsculas"),
            ("Critério de classificação", criterio),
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

        pend.to_excel(xw, sheet_name="Pendências", index=False)
        ws = xw.sheets["Pendências"]
        formata_tabela(ws, COLUNAS_PENDENCIAS, len(pend))
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUNAS_PENDENCIAS))}{len(pend) + 1}"


# ------------------------------------------------------------------ Processamento
def processar(log_path: Path, rel_path: Path, saida: Path | None = None) -> dict:
    """Executa todos os passos e grava os dois arquivos. Usado pela linha de
    comando e pela interface gráfica (Interface_Boletim.py)."""
    log_path, rel_path = Path(log_path), Path(rel_path)
    log = le_planilha(log_path, [LOG_DATA, LOG_CODIGO, LOG_ACAO])
    rel = le_planilha(rel_path, [REL_CODIGO])
    mesclado, resumo = mescla(log, rel)
    if mesclado.empty:
        raise ValueError("Nenhum código de projeto do Log foi encontrado no Relatório por Empresa. "
                         "Confira se os arquivos foram escolhidos na ordem certa.")

    com_relatorio_final = set(mesclado.loc[tem_arquivo(mesclado, PADRAO_FINALIZADO), "_cod"])
    iniciados_todos = classifica(mesclado, PADRAO_INICIADO, STATUS_INICIADO)
    iniciados = classifica(mesclado, PADRAO_INICIADO, STATUS_INICIADO, excluir=com_relatorio_final)
    finalizados = classifica(mesclado, PADRAO_FINALIZADO, STATUS_FINALIZADO)
    pend = pendencias(mesclado)
    resumo["Propostas descartadas (nova versão + relatório final no mês)"] = (
        len(iniciados_todos) - len(iniciados))

    mes, ano = descobre_periodo(mesclado, log_path)
    sufixo = f"{mes}_{ano}" if ano else mes
    saida = Path(saida) if saida else log_path.parent
    saida.mkdir(parents=True, exist_ok=True)

    arq_ini = saida / f"Projetos_Cadastrados_{sufixo}.xlsx"
    arq_fin = saida / f"Projetos_Finalizados_{sufixo}.xlsx"
    for arq in (arq_ini, arq_fin):
        try:
            if arq.exists():
                arq.open("a").close()
        except PermissionError:
            raise ValueError(f"O arquivo '{arq.name}' está aberto em outro programa (Excel?). "
                             "Feche-o e tente de novo.") from None
    escreve_arquivo(arq_ini, mesclado, resumo, iniciados, "Cadastrados", "Projetos iniciados",
                    f'Arquivo "{PADRAO_INICIADO}" e Status "{STATUS_INICIADO}", exceto projetos '
                    f'que também enviaram "{PADRAO_FINALIZADO}" no mês', pend)
    escreve_arquivo(arq_fin, mesclado, resumo, finalizados, "Projetos Finalizados",
                    "Projetos finalizados",
                    f'Arquivo "{PADRAO_FINALIZADO}" e Status "{STATUS_FINALIZADO}"', pend)

    return {"periodo": f"{mes}/{ano}" if ano else mes, "resumo": resumo,
            "cadastrados": len(iniciados), "finalizados": len(finalizados),
            "pendencias": pend, "arquivos": [arq_ini, arq_fin]}


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Projetos iniciados e finalizados no mês (OPEE). "
                                            "Sem argumentos, abre a interface gráfica.")
    p.add_argument("log", nargs="?", type=Path, help="Log de Inclusão do mês (.xlsx)")
    p.add_argument("relatorio", nargs="?", type=Path, help="Relatório por Empresa (.xlsx)")
    p.add_argument("--saida", type=Path, help="Pasta de saída (padrão: pasta do Log)")
    a = p.parse_args(argv)

    if not a.log and not a.relatorio:
        from Interface_Boletim import abrir_interface
        abrir_interface()
        return 0
    if not (a.log and a.relatorio):
        p.error("informe os dois arquivos (log e relatório) ou nenhum")

    try:
        r = processar(a.log, a.relatorio, a.saida)
    except ValueError as e:
        raise SystemExit(f"Erro: {e}")

    for k, v in r["resumo"].items():
        print(f"{k}: {v}")
    print(f"Projetos iniciados (cadastrados): {r['cadastrados']}")
    print(f"Projetos finalizados: {r['finalizados']}")
    print(f"Pendências: {len(r['pendencias'])}")
    for _, x in r["pendencias"].iterrows():
        print(f"  {x['Codigo do Projeto']} ({x['Distribuidora']}) - faltam no mês: "
              f"{x['Arquivos faltantes no mês'] or 'nenhum'}")
    print("\nArquivos gerados:\n  " + "\n  ".join(str(f) for f in r["arquivos"]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
