# -*- coding: utf-8 -*-
"""GeraDocs Lote v2.1 - Cooperadas.

Uso exclusivo para projetos aprovados e sem glosa.

Mudancas da v2.1 - Cooperadas:
1. Projetos cooperados: aceita o JSON final de um projeto com uma proponente e
   N cooperadas e preenche os modelos de templates/cooperadas. O tipo de JSON e
   reconhecido automaticamente; os lotes (blocos projeto_N) seguem como antes.
2. Nome e sigla das cooperadas vem da lista "cooperadas". O valor de cada
   empresa e lido no texto, primeiro no bloco razoabilidade, e so e aceito se a
   soma for igual ao valor reconhecido.
3. Os campos valor_reconhecido_proponente e valor_reconhecido_cooperada_N sao
   usados para conferir o texto. Se divergirem, nada e gerado. Se o texto nao
   trouxer a divisao, esses campos sao usados, com um aviso.
4. A linha COOPERADA das tabelas e o enderecamento do Oficio sao repetidos para
   cada cooperada.
5. Os modelos usam {{ sigla_n }} e {{ cnpj_n }} para a sigla e o CNPJ de cada
   cooperada. O extrato do Despacho traz o CNPJ de todas; por isso ele e
   obrigatorio na lista "cooperadas" do JSON.
6. Trava: se algum projeto nao estiver "Aprovado" ou tiver valor glosado, nenhum
   documento e gerado e o programa lista os projetos com problema.
7. Nova opcao --avaliador para informar o nome usado nos nomes dos arquivos
   (ex.: --avaliador Sheyla). Tem prioridade sobre o JSON.
8. Se o avaliador nao for informado nem identificado no JSON ou no nome do
   arquivo, o programa pergunta o nome antes de gerar os documentos. Com Enter
   em branco, ou em execucao sem terminal, continua usando "Avaliador".
9. Interface grafica em Interface_GeraDocs.py (atalho GeraDocs Cooperadas.bat).
10. Nos projetos cooperados, o nome dos arquivos comeca pelo tipo do documento e
    pelo codigo do projeto (ex.: NT_PE-06585-0020-2012_0XXX_...).

Historico da v2.0 (nova versao principal: altera a estrutura da Nota Tecnica):
1. A tabela de analise da Nota Tecnica deixa de ganhar uma linha por projeto.
   Agora a tabela inteira do modelo (cabecalho, linha de dados e linha de
   sumario) e replicada, gerando uma tabela independente para cada projeto.
2. Entre uma tabela e a seguinte e inserido um paragrafo vazio, copiado do
   paragrafo que segue a tabela no modelo (mesma formatacao).
3. Novo campo {{ sumario }} por projeto (sumario_N no JSON), com o texto
   explicativo do projeto. Quebras de linha do texto viram paragrafos
   separados dentro da celula, preservando a formatacao do modelo.
4. A celula do sumario passa a quebrar linha normalmente (o atributo "nao
   quebrar texto" do modelo e removido nela), evitando que a tabela
   ultrapasse a margem da pagina.
5. Cada tabela de projeto e mantida inteira na mesma pagina (linhas nao se
   dividem e ficam juntas com a seguinte), evitando tabelas partidas.
6. A tabela de valores da NT, o Oficio e o Despacho seguem como na v1.4.

Historico da v1.4:
1. O termo "Avaliador" nos nomes dos arquivos e substituido pelo nome do
   avaliador (ex.: Sheyla ou Felipe). O nome e lido do campo "avaliador" do
   JSON, se existir; caso contrario, e identificado no nome do arquivo JSON.
2. O nome do Oficio nao repete mais a sigla da empresa.

Historico da v1.3:
1. Alteração na formação dos nomes dos arquivos, por nomes menores e mais simples.
    Linhas 435, 439 e 444.

Historico da v1.2.2:
1. Gera um unico Despacho, sem repetir o documento por projeto.
2. Preenche {{ lista_codigos }} com todos os codigos do lote.
3. Expande a tabela do Despacho com uma linha por projeto.
4. Mantem uma unica linha de total ao final da tabela.

Historico da v1.2.1:
1. Aceita qualquer nome de arquivo JSON na pasta data.
2. Corrige a montagem do Despacho consolidado usando o primeiro projeto como documento-base.
3. Valida a existencia e a integridade basica dos arquivos DOCX gravados.

Historico da v1.2:
1. Aceita de 1 a 100 projetos por lote.
2. Gera uma unica Nota Tecnica, um unico Oficio e um unico Despacho consolidado.
3. Salva os tres documentos diretamente em uma unica pasta de output.
4. No Despacho consolidado, replica o modelo completo para cada projeto, com quebra de pagina entre eles.

Historico da v1.1:
1. Descobre automaticamente um arquivo data/CONSOLIDADO_*.json.
2. Mantem {{ sei }} e {{ data }} intactos nos templates.
3. Remove o negrito de todo o conteudo da segunda pagina do Despacho,
   a partir da segunda ocorrencia do cabecalho da ANEEL.

Dependencias: python-docx e num2words.
"""
from __future__ import annotations

import argparse
import copy
import json
import logging
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, Iterable, List, Mapping, Optional, Sequence, Tuple

from docx import Document
from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table, _Row
from docx.text.paragraph import Paragraph

try:
    from num2words import num2words
except ImportError:
    num2words = None

VERSAO = "2.1 - Cooperadas"
MAX_PROJETOS = 100
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_DATA_DIR = BASE_DIR / "data"
DEFAULT_TEMPLATES_DIR = BASE_DIR / "templates"
DEFAULT_OUTPUT_DIR = BASE_DIR / "output"
PASTA_MODELOS_COOPERADAS = "cooperadas"
NT_TEMPLATE = "Modelo_NT.docx"
OFICIO_TEMPLATE = "Modelo_Oficio.docx"
DESPACHO_TEMPLATE = "Modelo_Despacho.docx"

PLACEHOLDER_PATTERN = re.compile(r"{{\s*(.*?)\s*}}")
PROJECT_BLOCK_PATTERN = re.compile(r"^projeto_(\d+)$", re.IGNORECASE)
TRAILING_INDEX_PATTERN = re.compile(r"_(\d+)$")
INVALID_FILENAME_CHARS = re.compile(r'[\\/*?:"<>|\r\n\t]+')
PLACEHOLDERS_PRESERVADOS = {"sei", "data"}
DESPACHO_PAGE_HEADER = "AGENCIA NACIONAL DE ENERGIA ELETRICA"
AVALIADORES_CONHECIDOS = ("Sheyla", "Felipe")
AVALIADOR_PADRAO = "Avaliador"
CAMPOS_TABELA_ANALISE = ("codigo_projeto", "tipologia", "EE", "DRP", "RCB",
                         "recomenda", "sumario")

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
LOGGER = logging.getLogger("GeraDocsLote")


def strip_accents(value: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", value)
                   if unicodedata.category(c) != "Mn")


def normalize_key(key: Any) -> str:
    text = str(key).replace("{{", "").replace("}}", "")
    return strip_accents(" ".join(text.strip().split()).lower())


def normalize_label(value: Any) -> str:
    return strip_accents(" ".join(str(value or "").strip().lower().split()))


def display_text(value: Any) -> str:
    return "" if value is None else str(value)


def safe_filename(value: Any, fallback: str = "DOCUMENTO") -> str:
    text = INVALID_FILENAME_CHARS.sub("", display_text(value).strip())
    return re.sub(r"\s+", "_", text) or fallback


def codigo_para_nome(codigo: Any) -> str:
    return safe_filename(display_text(codigo).replace("/", "-"), "SEM_CODIGO")


def parse_decimal_br(value: Any) -> Optional[Decimal]:
    if value is None or value == "":
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = str(value).strip().replace("R$", "").replace(" ", "")
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".") if text.rfind(",") > text.rfind(".") else text.replace(",", "")
    elif "," in text:
        text = text.replace(".", "").replace(",", ".")
    try:
        return Decimal(text)
    except InvalidOperation:
        return None


def valor_monetario_por_extenso(value: Any) -> str:
    numero = parse_decimal_br(value)
    if numero is None:
        return ""
    if num2words is None:
        LOGGER.warning("Biblioteca num2words ausente; valor por extenso ficou vazio.")
        return ""
    numero = numero.quantize(Decimal("0.01"))
    reais = int(numero)
    centavos = int((numero - Decimal(reais)) * 100)
    partes: List[str] = []
    if reais:
        moeda = "real" if reais == 1 else "de reais" if reais % 1_000_000 == 0 else "reais"
        partes.append(f"{num2words(reais, lang='pt_BR')} {moeda}")
    if centavos:
        partes.append(f"{num2words(centavos, lang='pt_BR')} {'centavo' if centavos == 1 else 'centavos'}")
    return " e ".join(partes) if partes else "zero reais"


def localizar_json_consolidado(data_dir: Path) -> Path:
    """Localiza exatamente um arquivo JSON, independentemente do nome."""
    if not data_dir.exists():
        raise FileNotFoundError(f"Pasta data nao encontrada: {data_dir}")
    if not data_dir.is_dir():
        raise NotADirectoryError(f"O caminho data nao e uma pasta: {data_dir}")

    arquivos = sorted(
        (p for p in data_dir.iterdir()
         if p.is_file() and p.suffix.lower() == ".json"),
        key=lambda p: p.name.lower(),
    )
    if not arquivos:
        raise FileNotFoundError(
            f"Nenhum arquivo JSON encontrado em: {data_dir}"
        )
    if len(arquivos) > 1:
        nomes = "\n  - ".join(p.name for p in arquivos)
        raise ValueError(
            "Mais de um arquivo JSON foi encontrado na pasta data. "
            "Mantenha apenas o arquivo que sera processado ou informe o caminho com --json."
            f"\n  - {nomes}"
        )
    return arquivos[0]

def carregar_json(path: Path) -> Dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"JSON nao encontrado: {path}")
    with path.open("r", encoding="utf-8-sig") as file:
        data = json.load(file)
    if not isinstance(data, dict):
        raise ValueError("A raiz do JSON consolidado deve ser um objeto.")
    return data


def remover_sufixo_numerico(key: str, expected_index: int) -> str:
    match = TRAILING_INDEX_PATTERN.search(key)
    if match and int(match.group(1)) == expected_index:
        return key[:match.start()]
    return key


def extrair_projetos(dados: Mapping[str, Any]) -> List[Dict[str, Any]]:
    encontrados: List[Tuple[int, str, Mapping[str, Any]]] = []
    for block_key, block_value in dados.items():
        match = PROJECT_BLOCK_PATTERN.fullmatch(str(block_key).strip())
        if not match:
            continue
        if not isinstance(block_value, Mapping):
            raise ValueError(f"O bloco {block_key!r} deve ser um objeto JSON.")
        encontrados.append((int(match.group(1)), str(block_key), block_value))
    encontrados.sort(key=lambda x: x[0])

    projetos: List[Dict[str, Any]] = []
    codigos = set()
    for indice, block_key, block in encontrados:
        projeto: Dict[str, Any] = {"indice": indice, "bloco_origem": block_key}
        for raw_key, value in block.items():
            key = remover_sufixo_numerico(str(raw_key), indice)
            if key in projeto and projeto[key] != value:
                raise ValueError(f"Colisao de campos em {block_key}: {key!r}.")
            projeto[key] = value
        codigo = display_text(projeto.get("codigo_projeto")).strip()
        if not codigo:
            raise ValueError(f"Campo codigo_projeto_{indice} ausente em {block_key}.")
        if codigo in codigos:
            raise ValueError(f"Codigo de projeto duplicado: {codigo}.")
        codigos.add(codigo)
        projetos.append(projeto)
    if not projetos:
        raise ValueError("Nenhum bloco projeto_N foi encontrado no JSON.")
    if len(projetos) > MAX_PROJETOS:
        raise ValueError(
            f"O lote contem {len(projetos)} projetos; o limite e {MAX_PROJETOS}."
        )
    return projetos


class LoteNaoAprovadoError(ValueError):
    """O lote tem projeto nao aprovado ou com glosa."""


def tem_glosa(value: Any) -> bool:
    """Indica se ha valor glosado; um texto que nao e numero conta como glosa."""
    texto = display_text(value).replace("\xa0", " ").strip()
    return bool(texto) and parse_decimal_br(texto) != 0


def validar_lote_aprovado(dados: Mapping[str, Any],
                          projetos: Sequence[Mapping[str, Any]]) -> None:
    """Interrompe a geracao se algum projeto nao estiver aprovado ou tiver glosa.

    Os modelos afirmam que todos os projetos foram aprovados, sem glosa.
    """
    problemas: List[str] = []
    for projeto in projetos:
        motivos: List[str] = []
        recomenda = display_text(projeto.get("recomenda")).strip()
        if not recomenda:
            motivos.append("campo recomenda ausente ou vazio")
        elif normalize_label(recomenda).rstrip(".") != "aprovado":
            motivos.append(f"parecer: {recomenda}")
        if tem_glosa(projeto.get("glosado")):
            motivos.append(f"valor glosado: {projeto.get('glosado')}")
        if motivos:
            problemas.append(f"{projeto['codigo_projeto']} ({'; '.join(motivos)})")
    if tem_glosa(dados.get("glosado_total")):
        problemas.append(f"Total do lote (valor glosado: {dados.get('glosado_total')})")
    if problemas:
        raise LoteNaoAprovadoError(
            "Nenhum documento foi gerado. Este programa aceita somente lotes com "
            "todos os projetos aprovados e sem glosa. Verifique:\n  - "
            + "\n  - ".join(problemas)
        )


def iter_paragraphs(parent: Any) -> Iterable[Paragraph]:
    for paragraph in getattr(parent, "paragraphs", []):
        yield paragraph
    for table in getattr(parent, "tables", []):
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def iter_document_parts(doc: DocxDocument) -> Iterable[Any]:
    yield doc
    seen = set()
    for section in doc.sections:
        parts = (section.header, section.first_page_header, section.even_page_header,
                 section.footer, section.first_page_footer, section.even_page_footer)
        for part in parts:
            marker = id(part._element)
            if marker not in seen:
                seen.add(marker)
                yield part


def replace_in_paragraph(paragraph: Paragraph, mapping: Mapping[str, Any]) -> bool:
    full_text = "".join(run.text for run in paragraph.runs)
    if "{{" not in full_text:
        return False
    normalized = {normalize_key(k): display_text(v) for k, v in mapping.items()}

    def replacement(match: re.Match[str]) -> str:
        key = normalize_key(match.group(1))
        return normalized.get(key, match.group(0))

    new_text = PLACEHOLDER_PATTERN.sub(replacement, full_text)
    if new_text == full_text:
        return False
    linhas = new_text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    modelo_p = copy.deepcopy(paragraph._p) if len(linhas) > 1 else None
    definir_texto_paragrafo(paragraph, linhas[0])
    # Cada quebra de linha do valor vira um novo paragrafo com a mesma formatacao.
    anterior = paragraph._p
    for linha in linhas[1:]:
        novo_p = copy.deepcopy(modelo_p)
        anterior.addnext(novo_p)
        definir_texto_paragrafo(Paragraph(novo_p, paragraph._parent), linha)
        anterior = novo_p
    return True


def definir_texto_paragrafo(paragraph: Paragraph, texto: str) -> None:
    if paragraph.runs:
        paragraph.runs[0].text = texto
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(texto)


def process_doc_content(doc: DocxDocument, mapping: Mapping[str, Any]) -> None:
    for part in iter_document_parts(doc):
        for paragraph in iter_paragraphs(part):
            replace_in_paragraph(paragraph, mapping)


def unresolved_placeholders(doc: DocxDocument) -> List[str]:
    found = set()
    for part in iter_document_parts(doc):
        for paragraph in iter_paragraphs(part):
            text = "".join(run.text for run in paragraph.runs) or paragraph.text
            for match in PLACEHOLDER_PATTERN.finditer(text):
                if normalize_key(match.group(1)) not in PLACEHOLDERS_PRESERVADOS:
                    found.add(match.group(0))
    return sorted(found)


def row_text(row: _Row) -> str:
    return " | ".join(cell.text for cell in row.cells)


def row_has_placeholder(row: _Row, placeholder: str) -> bool:
    target = normalize_key(placeholder)
    return any(normalize_key(m.group(1)) == target
               for m in PLACEHOLDER_PATTERN.finditer(row_text(row)))


def clone_row_before(table: Table, source_row: _Row, target_row: _Row) -> _Row:
    new_tr = copy.deepcopy(source_row._tr)
    target_row._tr.addprevious(new_tr)
    index = list(table._tbl.tr_lst).index(new_tr)
    return table.rows[index]


def remove_row_object(table: Table, row: _Row) -> None:
    table._tbl.remove(row._tr)


def replace_in_row(row: _Row, mapping: Mapping[str, Any]) -> None:
    for cell in row.cells:
        for paragraph in iter_paragraphs(cell):
            replace_in_paragraph(paragraph, mapping)


def find_dynamic_nt_tables(doc: DocxDocument) -> Tuple[Table, Table]:
    analysis = None
    values = None
    for table in doc.tables:
        if not table.rows:
            continue
        header = normalize_label(row_text(table.rows[0]))
        if not any(row_has_placeholder(row, "codigo_projeto") for row in table.rows):
            continue
        if all(term in header for term in ("tipologia", "energia", "demanda", "rcb")):
            analysis = table
        elif "reconhecido" in header and "glosado" in header:
            values = table
    if analysis is None:
        raise ValueError("Tabela dinamica de analise da NT nao encontrada.")
    if values is None:
        raise ValueError("Tabela dinamica de valores da NT nao encontrada.")
    return analysis, values


def find_model_row_index(table: Table) -> int:
    matches = [idx for idx, row in enumerate(table.rows)
               if row_has_placeholder(row, "codigo_projeto")]
    if len(matches) != 1:
        raise ValueError(f"Esperada 1 linha-modelo; encontradas {len(matches)}.")
    return matches[0]


def render_dynamic_table(table: Table, projetos: Sequence[Mapping[str, Any]], fields: Sequence[str]) -> None:
    model_index = find_model_row_index(table)
    model_row = table.rows[model_index]
    target_row = table.rows[model_index + 1] if model_index + 1 < len(table.rows) else None
    for projeto in projetos:
        if target_row is not None:
            new_row = clone_row_before(table, model_row, target_row)
        else:
            new_tr = copy.deepcopy(model_row._tr)
            table._tbl.append(new_tr)
            new_row = table.rows[-1]
        replace_in_row(new_row, {field: projeto.get(field, "") for field in fields})
    remove_row_object(table, model_row)


def paragrafo_separador(table: Table) -> Any:
    """Modelo do paragrafo que separa as tabelas de analise.

    Usa o paragrafo vazio logo apos a tabela no modelo da NT, para manter a
    mesma formatacao; se nao houver, cria um paragrafo vazio simples.
    """
    seguinte = table._tbl.getnext()
    if (seguinte is not None and seguinte.tag == qn("w:p")
            and not "".join(seguinte.itertext()).strip()):
        return copy.deepcopy(seguinte)
    return OxmlElement("w:p")


def permitir_quebra_texto(table: Table, placeholder: str) -> None:
    """Remove o "nao quebrar texto" (w:noWrap) das celulas com o placeholder."""
    alvo = normalize_key(placeholder)
    for tc in table._tbl.iter(qn("w:tc")):
        texto = "".join(tc.itertext())
        if not any(normalize_key(m.group(1)) == alvo
                   for m in PLACEHOLDER_PATTERN.finditer(texto)):
            continue
        tc_pr = tc.find(qn("w:tcPr"))
        if tc_pr is not None:
            for no_wrap in tc_pr.findall(qn("w:noWrap")):
                tc_pr.remove(no_wrap)


def manter_tabela_na_mesma_pagina(table: Table) -> None:
    """Impede que a tabela seja dividida entre duas paginas."""
    linhas = list(table._tbl.iter(qn("w:tr")))
    for indice, tr in enumerate(linhas):
        tr_pr = tr.get_or_add_trPr()
        if tr_pr.find(qn("w:cantSplit")) is None:
            tr_pr.insert(0, OxmlElement("w:cantSplit"))
        if indice == len(linhas) - 1:
            continue
        for p in tr.iter(qn("w:p")):
            p_pr = p.get_or_add_pPr()
            if p_pr.find(qn("w:keepNext")) is None:
                p_pr._insert_keepNext(OxmlElement("w:keepNext"))


def preencher_tabela(table: Table, mapping: Mapping[str, Any]) -> None:
    for row in table.rows:
        replace_in_row(row, mapping)


def mapping_tabela_analise(projeto: Mapping[str, Any]) -> Dict[str, str]:
    mapping = {str(k): display_text(v) for k, v in projeto.items()
               if normalize_key(k) not in PLACEHOLDERS_PRESERVADOS}
    for campo in CAMPOS_TABELA_ANALISE:
        if not display_text(projeto.get(campo)).strip():
            LOGGER.warning("Projeto %s sem o campo %s_%s; celula ficara vazia.",
                           display_text(projeto.get("codigo_projeto")), campo,
                           projeto.get("indice"))
            mapping[campo] = ""
    return mapping


def render_tabelas_analise(analysis: Table, projetos: Sequence[Mapping[str, Any]]) -> None:
    """Gera uma tabela de analise completa para cada projeto.

    A tabela do modelo e usada pelo primeiro projeto; para os demais, uma copia
    integral da tabela original e inserida logo apos a anterior, separada por
    um paragrafo vazio.
    """
    find_model_row_index(analysis)  # valida que o modelo tem a linha de dados
    permitir_quebra_texto(analysis, "sumario")
    manter_tabela_na_mesma_pagina(analysis)
    modelo_tbl = copy.deepcopy(analysis._tbl)
    separador = paragrafo_separador(analysis)

    anterior = analysis._tbl
    for posicao, projeto in enumerate(projetos):
        if posicao == 0:
            tabela = analysis
        else:
            novo_sep = copy.deepcopy(separador)
            anterior.addnext(novo_sep)
            novo_tbl = copy.deepcopy(modelo_tbl)
            novo_sep.addnext(novo_tbl)
            tabela = Table(novo_tbl, analysis._parent)
        preencher_tabela(tabela, mapping_tabela_analise(projeto))
        anterior = tabela._tbl


def render_nt_tables(doc: DocxDocument, projetos: Sequence[Mapping[str, Any]]) -> None:
    analysis, values = find_dynamic_nt_tables(doc)
    render_tabelas_analise(analysis, projetos)
    render_dynamic_table(values, projetos,
                         ("codigo_projeto", "valor_reconhecido", "glosado"))

def find_dynamic_despacho_table(doc: DocxDocument) -> Table:
    """Localiza a tabela de valores do Despacho pela linha-modelo e cabecalho."""
    matches: List[Table] = []
    for table in doc.tables:
        if not table.rows:
            continue
        header = normalize_label(row_text(table.rows[0]))
        has_model = any(row_has_placeholder(row, "codigo_projeto")
                        for row in table.rows)
        if (has_model and "codigo do projeto" in header
                and "valor reconhecido" in header
                and "valor glosado" in header):
            matches.append(table)
    if len(matches) != 1:
        raise ValueError(
            "Esperada 1 tabela dinamica no Despacho; "
            f"encontradas {len(matches)}."
        )
    return matches[0]


def render_despacho_table(doc: DocxDocument,
                           projetos: Sequence[Mapping[str, Any]]) -> None:
    table = find_dynamic_despacho_table(doc)
    render_dynamic_table(
        table, projetos,
        ("codigo_projeto", "valor_reconhecido", "glosado")
    )


def montar_lista_codigos(projetos: Sequence[Mapping[str, Any]]) -> str:
    return "; ".join(display_text(p.get("codigo_projeto")) for p in projetos)


def build_global_mapping(dados: Mapping[str, Any], projetos: Sequence[Mapping[str, Any]]) -> Dict[str, str]:
    mapping = {
        str(key): display_text(value)
        for key, value in dados.items()
        if not PROJECT_BLOCK_PATTERN.fullmatch(str(key))
        and not isinstance(value, (dict, list))
        and normalize_key(key) not in PLACEHOLDERS_PRESERVADOS
    }
    mapping["lista_codigos"] = montar_lista_codigos(projetos)
    mapping["codigo_projeto_n"] = mapping["lista_codigos"]
    return mapping


def build_despacho_mapping(dados: Mapping[str, Any], projeto: Mapping[str, Any]) -> Dict[str, str]:
    mapping = build_global_mapping(dados, [projeto])
    mapping.update({str(k): display_text(v) for k, v in projeto.items()
                    if normalize_key(k) not in PLACEHOLDERS_PRESERVADOS})
    mapping["valor_reconhecido_extenso"] = (
        display_text(projeto.get("valor_reconhecido_extenso"))
        or valor_monetario_por_extenso(projeto.get("valor_reconhecido"))
    )
    mapping.setdefault("glosado", "R$ 0,00")
    mapping.pop("sei", None)
    mapping.pop("data", None)
    return mapping


def remover_negrito_segunda_pagina_despacho(doc: DocxDocument) -> None:
    """Remove negrito do corpo a partir da segunda repeticao do cabecalho da ANEEL."""
    ocorrencias = 0
    segunda_pagina = False
    for paragraph in doc.paragraphs:
        texto = normalize_label(paragraph.text).upper()
        if DESPACHO_PAGE_HEADER in texto:
            ocorrencias += 1
            if ocorrencias == 2:
                segunda_pagina = True
        if segunda_pagina:
            for run in paragraph.runs:
                run.bold = False
    if ocorrencias < 2:
        LOGGER.warning(
            "Nao foi possivel identificar a segunda pagina do Despacho pelo cabecalho; "
            "nenhuma alteracao global de negrito foi aplicada."
        )


def perguntar_avaliador() -> str:
    """Pergunta o nome do avaliador; devolve "" se nao houver terminal ou resposta."""
    if sys.stdin is None or not sys.stdin.isatty():
        return ""
    sugestoes = ", ".join(AVALIADORES_CONHECIDOS)
    try:
        resposta = input(f"Nome do avaliador (ex.: {sugestoes}; "
                         f"Enter = {AVALIADOR_PADRAO}): ")
    except EOFError:
        return ""
    return resposta.strip()


def detectar_avaliador(dados: Mapping[str, Any], json_path: Path) -> str:
    """Avaliador indicado no JSON ou no nome do arquivo; "" se nao houver."""
    for key, value in dados.items():
        if normalize_key(key) == "avaliador" and display_text(value).strip():
            return display_text(value).strip()

    nome_arquivo = normalize_label(json_path.stem)
    encontrados = [nome for nome in AVALIADORES_CONHECIDOS
                   if re.search(rf"(?<![a-z]){normalize_label(nome)}(?![a-z])", nome_arquivo)]
    if len(encontrados) > 1:
        LOGGER.warning("Mais de um avaliador no nome do JSON: %s.", ", ".join(encontrados))
    return encontrados[0] if len(encontrados) == 1 else ""


def identificar_avaliador(dados: Mapping[str, Any], json_path: Path,
                          informado: Optional[str] = None) -> str:
    """Obtem o nome do avaliador para compor os nomes dos arquivos.

    Ordem de busca:
    1. Nome informado na opcao --avaliador.
    2. Campo "avaliador" na raiz do JSON (qualquer nome e aceito).
    3. Nome de um avaliador conhecido (Sheyla, Felipe) no nome do arquivo JSON,
       sem diferenciar maiusculas/minusculas nem acentos.
    4. Pergunta ao usuario, quando ha terminal.
    Se nada for encontrado, usa "Avaliador" e registra um aviso.
    """
    if informado and informado.strip():
        return informado.strip()

    detectado = detectar_avaliador(dados, json_path)
    if detectado:
        return detectado

    resposta = perguntar_avaliador()
    if resposta:
        return resposta
    LOGGER.warning("Avaliador nao identificado; usando %r. Informe o nome com "
                   "--avaliador ou no campo \"avaliador\" do JSON.", AVALIADOR_PADRAO)
    return AVALIADOR_PADRAO


def nome_nt(sigla: str, avaliador: str) -> str:
    a = safe_filename(avaliador, AVALIADOR_PADRAO)
    return f"PE_Nota_Tecnica_0XXX_{a}_{safe_filename(sigla, 'SIGLA')}_48547.XXXXXXXX-00-PEE.docx"


def nome_oficio(sigla: str, avaliador: str) -> str:
    a = safe_filename(avaliador, AVALIADOR_PADRAO)
    return f"PE_Oficio_0XXX_{a}_{safe_filename(sigla, 'SIGLA')}_48547.XXXXXXXX2026-00-PEE.docx"


def nome_despacho(sigla: str, avaliador: str) -> str:
    a = safe_filename(avaliador, AVALIADOR_PADRAO)
    return f"PE_Despacho_0XXX_{a}_{safe_filename(sigla, 'SIGLA')}_48547.XXXXXXXX2026-00-PEE.docx"


def require_template(path: Path) -> None:
    if not path.exists():
        raise FileNotFoundError(f"Template nao encontrado: {path}")


def save_checked(doc: DocxDocument, output_path: Path, document_name: str) -> None:
    pending = unresolved_placeholders(doc)
    if pending:
        LOGGER.warning("%s contem placeholders nao preenchidos: %s",
                       document_name, ", ".join(pending))
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    if not output_path.exists() or output_path.stat().st_size == 0:
        raise IOError(f"O arquivo nao foi gravado corretamente: {output_path}")
    # Reabre o DOCX para confirmar que o pacote gerado e legivel pelo python-docx.
    Document(output_path)
    LOGGER.info("Criado: %s", output_path)


def gerar_nota_tecnica(dados, projetos, template_path: Path, output_dir: Path,
                       avaliador: str = AVALIADOR_PADRAO) -> Path:
    require_template(template_path)
    doc = Document(template_path)
    render_nt_tables(doc, projetos)
    process_doc_content(doc, build_global_mapping(dados, projetos))
    path = output_dir / nome_nt(display_text(dados.get("sigla")), avaliador)
    save_checked(doc, path, "Nota Tecnica")
    return path


def gerar_oficio(dados, projetos, template_path: Path, output_dir: Path,
                 avaliador: str = AVALIADOR_PADRAO) -> Path:
    require_template(template_path)
    doc = Document(template_path)
    process_doc_content(doc, build_global_mapping(dados, projetos))
    path = output_dir / nome_oficio(display_text(dados.get("sigla")), avaliador)
    save_checked(doc, path, "Oficio")
    return path


def gerar_despacho(dados, projetos, template_path: Path, output_dir: Path,
                   avaliador: str = AVALIADOR_PADRAO) -> Path:
    """Gera um unico Despacho com uma linha de tabela para cada projeto."""
    require_template(template_path)
    if not projetos:
        raise ValueError("Nao ha projetos para gerar o Despacho.")

    doc = Document(template_path)

    # Replica somente a linha-modelo da tabela, uma vez para cada projeto.
    render_despacho_table(doc, projetos)

    # Preenche lista_codigos, totais e demais campos globais em todo o documento,
    # inclusive nas linhas clonadas da tabela.
    mapping = build_global_mapping(dados, projetos)
    mapping.setdefault("glosado", display_text(dados.get("glosado_total")) or "R$ 0,00")
    process_doc_content(doc, mapping)

    remover_negrito_segunda_pagina_despacho(doc)
    path = output_dir / nome_despacho(display_text(dados.get("sigla")), avaliador)
    save_checked(doc, path, "Despacho consolidado")
    return path

# ---------------------------------------------------------------------------
# Projetos cooperados (uma proponente e N cooperadas)
# ---------------------------------------------------------------------------

class CooperadasError(ValueError):
    """Dados da proponente ou das cooperadas ausentes ou divergentes."""


VALOR_PATTERN = re.compile(r"R\$\s*(\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|\d+(?:,\d{1,2})?)")
FIM_DE_FRASE = re.compile(r"(?<!S\.A)(?<!\bCia)[.!?]\s+(?=[A-Z])")
SUFIXO_EMPRESA = re.compile(
    r"\s*(?:[-,(]\s*)?\b(?:distribuidora de energia|distribuicao de energia|"
    r"distribuidora|distribuicao|S\.?\s?/?A\.?|ltda\.?)\W*$", re.IGNORECASE)
ORDINAIS = ("primeira", "segunda", "terceira", "quarta", "quinta",
            "sexta", "setima", "oitava", "nona", "decima")
# A divisao dos valores costuma estar na razoabilidade; os demais blocos so sao
# consultados se ela nao for encontrada ali.
BLOCOS_COM_VALORES = ("razoabilidade", "conclusao", "viabilidade", "regulamentacao",
                      "beneficios", "sumario")


def formatar_reais(valor: Decimal) -> str:
    texto = f"{valor.quantize(Decimal('0.01')):,.2f}"
    return "R$ " + texto.replace(",", "_").replace(".", ",").replace("_", ".")


def eh_projeto_cooperado(dados: Mapping[str, Any]) -> bool:
    """Reconhece o JSON de um unico projeto com cooperadas."""
    if any(PROJECT_BLOCK_PATTERN.fullmatch(str(k).strip()) for k in dados):
        return False
    return (normalize_label(dados.get("cooperado")) == "sim"
            or bool(dados.get("cooperadas")))


def extrair_cooperadas(dados: Mapping[str, Any]) -> List[Dict[str, str]]:
    """Le nome, sigla e CNPJ da lista cooperadas (chaves nome_n, nome_1 ou nome)."""
    itens = dados.get("cooperadas")
    if not isinstance(itens, list) or not itens:
        raise CooperadasError('O projeto e cooperado, mas a lista "cooperadas" do JSON '
                              "esta ausente ou vazia.")
    cooperadas: List[Dict[str, str]] = []
    for posicao, item in enumerate(itens, start=1):
        if not isinstance(item, Mapping):
            raise CooperadasError(f"A cooperada {posicao} deve ser um objeto JSON.")
        campos = {re.sub(r"_(?:n|\d+)$", "", normalize_key(k)): display_text(v).strip()
                  for k, v in item.items()}
        for campo in ("nome", "sigla", "cnpj"):
            if not campos.get(campo):
                raise CooperadasError(f"A cooperada {posicao} esta sem o campo {campo}.")
        cooperadas.append({"nome": campos["nome"], "sigla": campos["sigla"],
                           "cnpj": campos["cnpj"]})
    informado = display_text(dados.get("n_cooperadas")).strip()
    if informado and informado != str(len(cooperadas)):
        raise CooperadasError(f"n_cooperadas informa {informado}, mas a lista cooperadas "
                              f"tem {len(cooperadas)}.")
    return cooperadas


def texto_para_busca(value: Any) -> str:
    texto = strip_accents(display_text(value))
    texto = re.sub(r"[\u2010-\u2015\u2212]", "-", texto)
    return " ".join(texto.split())


def nomes_da_empresa(nome: str) -> List[str]:
    """Nome completo e nome curto (sem "Distribuidora de Energia S.A.")."""
    completo = texto_para_busca(nome)
    curto = completo
    while True:
        reduzido = SUFIXO_EMPRESA.sub("", curto).strip(" -,(")
        if reduzido == curto or not reduzido:
            break
        curto = reduzido
    return [completo] if curto == completo else [completo, curto]


def montar_buscador_empresas(empresas: Sequence[Mapping[str, str]]):
    """Devolve uma funcao que acha as empresas citadas em um texto.

    empresas[0] e a proponente; as demais sao as cooperadas, na ordem do JSON.
    """
    donos: Dict[str, set] = {}
    padroes: Dict[str, str] = {}

    def incluir(chave: str, padrao: str, indice: int) -> None:
        donos.setdefault(chave, set()).add(indice)
        padroes[chave] = padrao

    for i, empresa in enumerate(empresas):
        for nome in nomes_da_empresa(empresa["nome"]):
            incluir(nome.lower(), f"(?i:{re.escape(nome)})", i)
        sigla = texto_para_busca(empresa["sigla"])
        # A sigla diferencia maiusculas para nao casar com palavras comuns.
        incluir("sigla:" + sigla, re.escape(sigla), i)
    incluir("proponente", "(?i:proponente)", 0)
    for i in range(1, len(empresas)):
        incluir(f"cooperada {i}", rf"(?i:cooperada\s+(?:n[.o]*\s*)?0*{i})", i)
        if i <= len(ORDINAIS):
            incluir(f"{ORDINAIS[i - 1]} cooperada", rf"(?i:{ORDINAIS[i - 1]}\s+cooperada)", i)
    if len(empresas) == 2:
        incluir("cooperada", "(?i:cooperada)", 1)

    # Um termo comum a duas empresas nao identifica nenhuma delas.
    chaves = sorted((k for k, d in donos.items() if len(d) == 1),
                    key=lambda k: -len(k.replace("sigla:", "")))
    regex = re.compile("|".join(rf"(?P<g{n}>(?<!\w){padroes[k]}(?!\w))"
                                for n, k in enumerate(chaves)))
    indices = {f"g{n}": next(iter(donos[k])) for n, k in enumerate(chaves)}
    return lambda texto: [(m.start(), indices[m.lastgroup]) for m in regex.finditer(texto)]


def candidatos_no_texto(texto: str, buscar, total: Decimal) -> List[Dict[int, set]]:
    """Associa valores a empresas segundo tres formas de redacao.

    [0] valor antes da empresa: "R$ X da proponente e R$ Y da cooperada";
    [1] empresa antes do valor: "a proponente investiu R$ X e a cooperada, R$ Y";
    [2] "a proponente e a cooperada investiram, respectivamente, R$ X e R$ Y".
    """
    formas: List[Dict[int, set]] = [{}, {}, {}]
    for frase in FIM_DE_FRASE.split(texto):
        empresas = buscar(frase)
        valores = [(m.start(), parse_decimal_br(m.group(1))) for m in VALOR_PATTERN.finditer(frase)]
        eventos = sorted([(p, "E", i) for p, i in empresas] + [(p, "V", v) for p, v in valores],
                         key=lambda e: e[0])
        for (_, tipo_a, a), (_, tipo_b, b) in zip(eventos, eventos[1:]):
            if tipo_a == "V" and tipo_b == "E":
                formas[0].setdefault(b, set()).add(a)
            elif tipo_a == "E" and tipo_b == "V":
                formas[1].setdefault(a, set()).add(b)
        if "respectivamente" in frase.lower():
            ordem = list(dict.fromkeys(i for _, i in empresas))
            quantias = [v for _, v in valores if v != total]
            if len(ordem) == len(quantias):
                for i, v in zip(ordem, quantias):
                    formas[2].setdefault(i, set()).add(v)
    # O total e valores zerados nao sao a parcela de uma empresa.
    return [{i: {v for v in vs if v and v != total} for i, vs in f.items()} for f in formas]


def combinacoes_que_fecham(candidatos: Mapping[int, set], n: int, total: Decimal) -> set:
    """Combinacoes (um valor por empresa) cuja soma e o valor reconhecido."""
    solucoes = set()

    def tentar(i: int, escolhidos: Tuple[Decimal, ...], soma: Decimal) -> None:
        if soma > total:
            return
        if i == n:
            if soma == total:
                solucoes.add(escolhidos)
            return
        for valor in candidatos.get(i, ()):
            tentar(i + 1, escolhidos + (valor,), soma + valor)

    tentar(0, (), Decimal(0))
    return solucoes


def ler_valores_no_texto(dados: Mapping[str, Any], empresas: Sequence[Mapping[str, str]],
                         total: Decimal) -> Tuple[str, set]:
    """Procura no texto a parcela de cada empresa; a soma tem de fechar o total.

    Devolve o bloco usado e as combinacoes possiveis (mais de uma = ambiguo).
    """
    buscar = montar_buscador_empresas(empresas)
    for bloco in BLOCOS_COM_VALORES:
        formas = candidatos_no_texto(texto_para_busca(dados.get(bloco)), buscar, total)
        solucoes = set()
        for forma in formas:
            solucoes |= combinacoes_que_fecham(forma, len(empresas), total)
        if not solucoes:
            # Redacao mista: parte antes e parte depois do nome da empresa.
            juntos: Dict[int, set] = {}
            for forma in formas:
                for i, valores in forma.items():
                    juntos.setdefault(i, set()).update(valores)
            solucoes = combinacoes_que_fecham(juntos, len(empresas), total)
        if solucoes:
            return bloco, solucoes
    return "", set()


def definir_valores(dados: Mapping[str, Any], empresas: Sequence[Mapping[str, str]],
                    total: Decimal) -> List[Decimal]:
    """Valor da proponente e de cada cooperada, na ordem de empresas.

    A fonte e o texto (primeiro a razoabilidade). Os campos valor_reconhecido_*
    do JSON servem de conferencia, ou de fonte se o texto nao trouxer a divisao.
    """
    nomes = ["valor_reconhecido_proponente"] + [
        f"valor_reconhecido_cooperada_{i}" for i in range(1, len(empresas))]
    campos = [parse_decimal_br(display_text(dados.get(n)).replace("\xa0", " ")) for n in nomes]
    bloco, solucoes = ler_valores_no_texto(dados, empresas, total)

    def descrever(valores: Sequence[Optional[Decimal]]) -> str:
        return "; ".join(f"{e['sigla']} = {formatar_reais(v) if v is not None else 'ausente'}"
                         for e, v in zip(empresas, valores))

    if solucoes:
        compativeis = [s for s in solucoes
                       if all(c is None or c == v for c, v in zip(campos, s))]
        if len(compativeis) == 1:
            LOGGER.info("Valores lidos no bloco %r: %s", bloco, descrever(compativeis[0]))
            return list(compativeis[0])
        opcoes = "\n  - ".join(f"Texto ({bloco}): {descrever(s)}" for s in sorted(solucoes))
        if compativeis:
            raise CooperadasError("O texto permite mais de uma divisao dos valores. Informe os "
                                  f"campos {', '.join(nomes)} no JSON.\n  - {opcoes}")
        raise CooperadasError("Os valores do texto divergem dos campos valor_reconhecido_* do "
                              f"JSON. Verifique:\n  - {opcoes}\n  - Campos: {descrever(campos)}")

    if all(c is not None for c in campos) and sum(campos) == total:
        LOGGER.warning("A divisao dos valores nao foi encontrada no texto; usando os campos do "
                       "JSON: %s", descrever(campos))
        return list(campos)
    raise CooperadasError(
        "Nao foi possivel identificar o valor da proponente e de cada cooperada com soma igual "
        f"ao valor reconhecido ({formatar_reais(total)}).\n  - Campos: {descrever(campos)}")


def sem_glosa_ou_erro(dados: Mapping[str, Any]) -> None:
    """Aplica a trava de lote aprovado ao JSON de projeto cooperado."""
    projeto = {"codigo_projeto": display_text(dados.get("codigo_projeto")).strip(),
               "recomenda": dados.get("recomenda"), "glosado": dados.get("glosado")}
    for chave, valor in dados.items():
        if "glosado" in normalize_key(chave) and tem_glosa(valor):
            projeto["glosado"] = valor
            break
    validar_lote_aprovado({}, [projeto])


def preparar_cooperado(dados: Mapping[str, Any]) -> Dict[str, Any]:
    """Valida o JSON e monta os campos dos modelos de projetos cooperados."""
    for campo in ("codigo_projeto", "empresa_proponente", "sigla"):
        if not display_text(dados.get(campo)).strip():
            raise CooperadasError(f"Campo {campo} ausente ou vazio no JSON.")
    sem_glosa_ou_erro(dados)
    cooperadas = extrair_cooperadas(dados)
    empresas = [{"nome": display_text(dados["empresa_proponente"]).strip(),
                 "sigla": display_text(dados["sigla"]).strip()}] + cooperadas
    for i, empresa in enumerate(empresas):
        LOGGER.info("%s: %s (%s)", f"Cooperada {i}" if i else "Proponente",
                    empresa["nome"], empresa["sigla"])

    total = parse_decimal_br(display_text(dados.get("valor_reconhecido")).replace("\xa0", " "))
    if not total:
        raise CooperadasError("Campo valor_reconhecido ausente ou invalido no JSON.")
    pee = parse_decimal_br(display_text(dados.get("valor_recursos_pee")).replace("\xa0", " "))
    if pee is not None and pee != total:
        raise CooperadasError(
            f"O valor reconhecido ({formatar_reais(total)}) difere dos recursos do PEE "
            f"({formatar_reais(pee)}), mas o projeto esta aprovado e sem glosa.")
    valores = definir_valores(dados, empresas, total)
    for cooperada, valor in zip(cooperadas, valores[1:]):
        cooperada["valor"] = formatar_reais(valor)

    campos = build_global_mapping(dados, [dados])
    campos.update({
        "empresa_proponente": empresas[0]["nome"],
        "sigla": empresas[0]["sigla"],
        "valor_reconhecido_proponente": formatar_reais(valores[0]),
        "valor_reconhecido_total": formatar_reais(total),
        "valor_reconhecido_total_extenso": (
            display_text(dados.get("valor_reconhecido_extenso")).strip()
            or valor_monetario_por_extenso(total)),
        "glosado": "R$ 0,00",
    })
    return {"campos": campos, "cooperadas": cooperadas}


def listar_em_texto(itens: Sequence[str]) -> str:
    return itens[0] if len(itens) == 1 else ", ".join(itens[:-1]) + " e " + itens[-1]


# Nome da cooperada seguido da sigla ("Nome - SIGLA") ou do CNPJ ("Nome, CNPJ: N").
# O trecho inteiro e repetido para cada cooperada.
SIGLA_COOPERADA_PATTERN = re.compile(
    r"{{\s*empresa_cooperada\s*}}(\s*[-\u2013\u2014]\s*){{\s*sigla(?:_n)?\s*}}")
CNPJ_COOPERADA_PATTERN = re.compile(
    r"{{\s*empresa_cooperada\s*}}(\s*,?\s*CNPJ\s*:?\s*){{\s*cnpj_n\s*}}", re.IGNORECASE)


def substituir_nos_runs(paragraph: Paragraph, campos: Mapping[str, str],
                        cooperadas: Sequence[Mapping[str, str]]) -> None:
    """Substitui os campos sem alterar a formatacao (negrito) do restante do texto.

    {{ sigla }} logo apos {{ empresa_cooperada }} e a sigla da cooperada, assim
    como {{ sigla_n }}; nos demais casos, {{ sigla }} e a da proponente.
    """
    runs = paragraph.runs
    texto = "".join(run.text for run in runs)
    if "{{" not in texto:
        return
    normalizados = {normalize_key(k): v for k, v in campos.items()}
    normalizados["empresa_cooperada"] = listar_em_texto([c["nome"] for c in cooperadas])
    normalizados["sigla_n"] = listar_em_texto([c["sigla"] for c in cooperadas])
    normalizados["cnpj_n"] = listar_em_texto([c["cnpj"] for c in cooperadas])
    trocas: List[Tuple[int, int, str]] = []
    for pattern, campo in ((SIGLA_COOPERADA_PATTERN, "sigla"), (CNPJ_COOPERADA_PATTERN, "cnpj")):
        for m in pattern.finditer(texto):
            trocas.append((m.start(), m.end(), listar_em_texto(
                [f"{c['nome']}{m.group(1)}{c[campo]}" for c in cooperadas])))
    for m in PLACEHOLDER_PATTERN.finditer(texto):
        chave = normalize_key(m.group(1))
        if chave in normalizados and not any(a <= m.start() < b for a, b, _ in trocas):
            trocas.append((m.start(), m.end(), normalizados[chave]))
    if any("\n" in novo for _, _, novo in trocas):
        # Texto com varios paragrafos (sumario): cria um paragrafo por linha.
        replace_in_paragraph(paragraph, normalizados)
        return

    inicios, posicao = [], 0
    for run in runs:
        inicios.append(posicao)
        posicao += len(run.text)
    # De tras para frente, para as posicoes anteriores continuarem validas.
    for inicio, fim, novo in sorted(trocas, reverse=True):
        for i in range(len(runs) - 1, -1, -1):
            conteudo = runs[i].text
            a = max(inicio - inicios[i], 0)
            b = min(fim - inicios[i], len(conteudo))
            if a >= b:
                continue
            comeca_aqui = inicio >= inicios[i]
            runs[i].text = conteudo[:a] + (novo if comeca_aqui else "") + conteudo[b:]


def preencher_paragrafos(parent: Any, campos: Mapping[str, str],
                         cooperadas: Sequence[Mapping[str, str]]) -> None:
    for paragraph in list(iter_paragraphs(parent)):
        substituir_nos_runs(paragraph, campos, cooperadas)


def manter_titulo_com_tabela(table: Table) -> None:
    """Mantem o titulo "Tabela N: ..." na mesma pagina da tabela que o segue."""
    paragrafos: List[Paragraph] = []
    for p in table._tbl.itersiblings(qn("w:p"), preceding=True):
        paragrafos.append(Paragraph(p, table._parent))
        if paragrafos[-1].text.strip():
            break
    if paragrafos and normalize_label(paragrafos[-1].text).startswith("tabela"):
        for paragraph in paragrafos:
            paragraph.paragraph_format.keep_with_next = True


def preencher_tabela_valores(doc: DocxDocument, dados_coop: Mapping[str, Any]) -> None:
    """Repete a linha COOPERADA da tabela de valores, uma vez por cooperada."""
    modelos = [(t, r) for t in doc.tables for r in t.rows
               if row_has_placeholder(r, "empresa_cooperada")]
    if len(modelos) != 1:
        raise ValueError("Esperada 1 linha de cooperada na tabela de valores; "
                         f"encontradas {len(modelos)}.")
    table, model_row = modelos[0]
    for cooperada in dados_coop["cooperadas"]:
        nova = clone_row_before(table, model_row, model_row)
        campos = dict(dados_coop["campos"])
        campos["valor_reconhecido_cooperada"] = cooperada["valor"]
        for cell in nova.cells:
            preencher_paragrafos(cell, campos, [cooperada])
    remove_row_object(table, model_row)
    manter_tabela_na_mesma_pagina(table)
    manter_titulo_com_tabela(table)


def repetir_enderecamento_oficio(doc: DocxDocument, dados_coop: Mapping[str, Any]) -> None:
    """Repete no Oficio o nome da cooperada e a linha "Cidade - Estado"."""
    for paragraph in list(doc.paragraphs):
        if normalize_key(paragraph.text) != "empresa_cooperada":
            continue
        bloco = [paragraph._p]
        seguinte = next(paragraph._p.itersiblings(qn("w:p")), None)
        if (seguinte is not None
                and normalize_label(Paragraph(seguinte, paragraph._parent).text) == "cidade - estado"):
            bloco.append(seguinte)
        modelo = [copy.deepcopy(p) for p in bloco]
        ultimo = bloco[-1]
        for i, cooperada in enumerate(dados_coop["cooperadas"]):
            atual = bloco if i == 0 else [copy.deepcopy(p) for p in modelo]
            if i:
                for p in atual:
                    ultimo.addnext(p)
                    ultimo = p
            substituir_nos_runs(Paragraph(atual[0], paragraph._parent),
                                dados_coop["campos"], [cooperada])
        return


def nome_cooperado(tipo: str, codigo: Any, nome_lote: str) -> str:
    """Nome do lote com o tipo e o codigo do projeto no lugar do inicio.

    Ex.: NT_PE-06585-0020-2012_0XXX_Sheyla_EMG_48547.XXXXXXXX-00-PEE.docx
    """
    restante = nome_lote[nome_lote.index("_0XXX_"):]
    return f"{tipo}_{codigo_para_nome(codigo)}{restante}"


def gerar_cooperado(dados: Mapping[str, Any], templates_dir: Path, output_dir: Path,
                    json_path: Path, avaliador: Optional[str]) -> Dict[str, Any]:
    """Gera NT, Oficio e Despacho de um projeto com proponente e N cooperadas."""
    dados_coop = preparar_cooperado(dados)
    campos, cooperadas = dados_coop["campos"], dados_coop["cooperadas"]
    nome = identificar_avaliador(dados, json_path, avaliador)
    LOGGER.info("Avaliador: %s", nome)
    for campo in CAMPOS_TABELA_ANALISE:
        if not campos.get(campo, "").strip():
            LOGGER.warning("Campo %s ausente no JSON; celula ficara vazia.", campo)
            campos[campo] = ""

    documentos = {
        "nota_tecnica": (NT_TEMPLATE, nome_nt, "NT", "Nota Tecnica"),
        "oficio": (OFICIO_TEMPLATE, nome_oficio, "Oficio", "Oficio"),
        "despacho": (DESPACHO_TEMPLATE, nome_despacho, "Despacho", "Despacho"),
    }
    for template, *_ in documentos.values():
        require_template(templates_dir / template)
    gerados: Dict[str, Any] = {}
    for chave, (template, nomear, tipo, descricao) in documentos.items():
        doc = Document(templates_dir / template)
        if chave == "oficio":
            repetir_enderecamento_oficio(doc, dados_coop)
        else:
            preencher_tabela_valores(doc, dados_coop)
        if chave == "nota_tecnica":
            for table in doc.tables:
                if any(row_has_placeholder(r, "sumario") for r in table.rows):
                    permitir_quebra_texto(table, "sumario")
                    manter_tabela_na_mesma_pagina(table)
        for part in iter_document_parts(doc):
            preencher_paragrafos(part, campos, cooperadas)
        path = output_dir / nome_cooperado(tipo, campos["codigo_projeto"],
                                           nomear(campos["sigla"], nome))
        save_checked(doc, path, descricao)
        gerados[chave] = path
    return gerados


def gerar_todos(json_path: Path, templates_dir: Path, output_dir: Path,
                avaliador: Optional[str] = None) -> Dict[str, Any]:
    dados = carregar_json(json_path)
    if eh_projeto_cooperado(dados):
        LOGGER.info("JSON carregado: %s (projeto cooperado)", json_path)
        return gerar_cooperado(dados, templates_dir / PASTA_MODELOS_COOPERADAS,
                               output_dir, json_path, avaliador)
    projetos = extrair_projetos(dados)
    LOGGER.info("JSON carregado: %s", json_path)
    LOGGER.info("Projetos identificados: %d", len(projetos))
    validar_lote_aprovado(dados, projetos)
    avaliador = identificar_avaliador(dados, json_path, avaliador)
    LOGGER.info("Avaliador: %s", avaliador)
    nt = gerar_nota_tecnica(dados, projetos, templates_dir / NT_TEMPLATE, output_dir, avaliador)
    oficio = gerar_oficio(dados, projetos, templates_dir / OFICIO_TEMPLATE, output_dir, avaliador)
    despacho = gerar_despacho(dados, projetos, templates_dir / DESPACHO_TEMPLATE, output_dir, avaliador)
    return {"nota_tecnica": nt, "oficio": oficio, "despacho": despacho}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=f"GeraDocs Lote v{VERSAO}")
    parser.add_argument(
        "--json", type=Path, default=None,
        help="JSON especifico. Se omitido, usa o unico arquivo .json existente em data/."
    )
    parser.add_argument("--templates", type=Path, default=DEFAULT_TEMPLATES_DIR)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT_DIR)
    parser.add_argument(
        "--avaliador", default=None,
        help="Nome do avaliador nos nomes dos arquivos. Se omitido, e lido do JSON "
             "ou do nome do arquivo; se nao for encontrado, o programa pergunta."
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    try:
        json_path = args.json if args.json is not None else localizar_json_consolidado(DEFAULT_DATA_DIR)
        result = gerar_todos(json_path, args.templates, args.output, args.avaliador)
    except (LoteNaoAprovadoError, CooperadasError) as exc:
        LOGGER.error("%s", exc)
        return 1
    except Exception as exc:
        LOGGER.exception("Falha na geracao: %s", exc)
        return 1
    LOGGER.info("Concluido: 1 NT, 1 Oficio e 1 Despacho.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
