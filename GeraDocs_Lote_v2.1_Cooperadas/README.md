# GeraDocs Lote v2.1 - Cooperadas

Gera a Nota Técnica, o Ofício e o Despacho em Word a partir de arquivos JSON de
projetos **aprovados e sem glosa**. Aceita:

- **projeto cooperado**: JSON final de um projeto, com uma proponente e uma ou mais cooperadas;
- **lote**: JSON consolidado com os blocos `projeto_1`, `projeto_2`…

## Uso pela interface

1. No Windows, dê dois cliques em `GeraDocs Cooperadas.bat`. Na primeira vez, ele instala as
   bibliotecas necessárias (é preciso ter o Python 3.9 ou superior).
2. Escolha a **entrada**: "Escolher arquivo…" para um JSON específico (ou vários, com Ctrl) ou
   "Escolher pasta…" para todos os JSONs de uma pasta, sem as subpastas. Os arquivos aparecem na
   lista, já conferidos; os que têm problema ficam em vermelho, com o motivo no quadro de baixo.
3. Escolha a **pasta de saída**. A sugestão é a subpasta `Documentos Word`, na pasta dos JSONs.
4. Informe o **avaliador**, que aparece no nome dos documentos. Em branco, vale o nome indicado no
   campo `avaliador` do JSON ou no nome do arquivo (Sheyla ou Felipe).
5. Clique em **Gerar documentos**.

Com mais de um JSON, cada um ganha uma subpasta com o seu nome. Documentos que já existem não são
substituídos: os novos recebem um número, como `(2)`.

## Nomes dos documentos

- Projeto cooperado: `NT_PE-06585-0020-2012_0XXX_Sheyla_EMG_48547.XXXXXXXX-00-PEE.docx`, e o mesmo com
  `Oficio` e `Despacho` no lugar de `NT`. No código do projeto, a barra vira hífen.
- Lote: `PE_Nota_Tecnica_0XXX_Sheyla_EMG_48547.XXXXXXXX-00-PEE.docx`, como na v2.0.

## Uso pela linha de comando

```
python GeraDocs_Lote_v2.1_Cooperadas.py --json arquivo.json --output pasta --avaliador Sheyla
```

Sem `--json`, usa o único arquivo JSON da pasta `data`. Aqui, documentos de mesmo nome são substituídos.

## Modelos

- `templates/cooperadas`: projetos cooperados
- `templates`: lotes

Os campos `{{ data }}` e `{{ sei }}` ficam para preenchimento manual, assim como os números dos
documentos, o destinatário e a cidade.

## Valores das cooperadas

O valor de cada empresa é lido no texto do JSON, primeiro no bloco `razoabilidade`. A soma precisa ser
igual a `valor_reconhecido`, e os valores precisam coincidir com `valor_reconhecido_proponente` e
`valor_reconhecido_cooperada_N`, quando existirem. Se não for assim, nada é gerado para aquele arquivo.
