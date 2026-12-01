# Boletim Trimestral – Coleta de Projetos Iniciados e Finalizados

O script `Coleta_Iniciados_Finalizados.py` cruza o **Log de Inclusão** de um mês com o
**Relatório por Empresa** do OPEE. O resultado são dois arquivos Excel: um com os projetos
**iniciados (cadastrados)** no mês e outro com os **finalizados**. Os dois trazem também
as **pendências**, que são projetos com relatório final enviado e status ainda não alterado.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `Interface_Boletim.py` | Interface gráfica: explica o programa e guia os 3 passos |
| `Boletim Trimestral.bat` | Atalho para abrir a interface no Windows com dois cliques |
| `Coleta_Iniciados_Finalizados.py` | Processamento. Também pode ser usado pela linha de comando |

## Requisitos

- Python 3.9 ou superior, com o `tkinter`. No Windows, o `tkinter` já vem no instalador
  oficial do Python.
- Bibliotecas `pandas` e `openpyxl`:

```bash
pip install pandas openpyxl
```

## Entradas

| Planilha | Conteúdo | Colunas usadas |
|---|---|---|
| **Log de Inclusão** do mês | Arquivos incluídos no OPEE no mês | `Data`, `Código do Projeto`, `Ação` |
| **Relatório por Empresa** | Cadastro geral de projetos do OPEE. Vale para qualquer mês, mesmo que o nome do arquivo traga um mês. | `Distribuidora`, `Codigo do Projeto`, `Titulo do Projeto`, `Tipologia`, `Custo Total`, `RCB Global`, `Energia Economizada MWh/Ano`, `Demanda Retirada na Ponta KW`, `Status`, `Executado` |

- No log, a coluna `Ação` traz o nome do arquivo enviado. Exemplo:
  `Nome_Arquivo:APLPEE00405_PROJETO_0147_S01.xml`.
- A `Data` do log vem como texto no padrão americano (`10/1/2026 10:23:59 AM`). O script
  converte para data.
- Se faltar alguma coluna obrigatória, o programa para e informa qual é. Isso também
  avisa quando o Log e o Relatório foram escolhidos trocados.

## Uso

### Interface gráfica (recomendado)

Dê dois cliques em **`Boletim Trimestral.bat`**. Também é possível abrir pelo terminal:

```bash
python Interface_Boletim.py
```

A janela explica o que o programa faz e pede três passos:

1. **Inclua o arquivo de Log de Inclusão** do mês (botão *Procurar…*).
2. **Inclua o arquivo de Relatório por Empresa** (botão *Procurar…*).
3. **Escolha onde guardar os arquivos de saída** (botão *Escolher pasta…*). Ao escolher o
   Log, a pasta dele é sugerida automaticamente.

Em seguida, clique em **Gerar planilhas**. O botão só fica ativo depois dos passos 1 e 2.
Ao terminar, o quadro *Resultado* mostra:

- o mês processado;
- as quantidades de cadastrados, finalizados e pendências, com os arquivos que faltaram;
- o resumo de cada etapa;
- o caminho dos dois arquivos gerados.

O botão **Abrir pasta de saída** abre a pasta no Explorer. Se algo der errado, a janela
mostra a mensagem de erro. Exemplos: arquivo errado, coluna faltando, planilha de saída
aberta no Excel.

### Linha de comando

```bash
python Coleta_Iniciados_Finalizados.py Log_Inclusao_Outubro.xlsx Relatorio_Por_Empresa.xlsx
```

```bash
python Coleta_Iniciados_Finalizados.py Log_Inclusao_Outubro.xlsx Relatorio_Por_Empresa.xlsx --saida PASTA
```

Se `--saida` não for informado, os arquivos são gravados na pasta do Log. Rodar
`Coleta_Iniciados_Finalizados.py` sem argumentos abre a interface gráfica.

## Regras

1. **Limpeza do log.** Os registros sem código de projeto são descartados. São registros
   de Chamadas Públicas, de anexos e de tipologias elegíveis.
2. **Mescla.** O log é mesclado com o relatório pelo código do projeto. A comparação
   ignora espaços nas pontas e diferenças de maiúsculas. Do log ficam **Data** e **Ação**,
   e os demais campos vêm do relatório. Cada linha do log vira uma linha, e duplicidades
   são mantidas nessa etapa.
3. **Classificação.** Usa o nome do arquivo na coluna Ação e o Status do projeto no
   Relatório por Empresa:

   | Lista | Nome do arquivo contém | Status |
   |---|---|---|
   | **Cadastrados** | `_PROJETO_` | Em execução |
   | **Finalizados** | `_RELATORIOFINAL` | Aguardando definição de avaliadores |

   - A comparação do Status ignora maiúsculas, acentos e espaços extras.
   - **Proposta com relatório final no mesmo mês:** um projeto que enviou `_PROJETO_` e
     `_RELATORIOFINAL` no mesmo mês **não** conta como cadastrado. O arquivo de projeto,
     nesse caso, é só uma nova versão de um arquivo antigo.
   - Projetos com outros Status não entram em nenhuma das duas listas.
4. **Duplicidades.** Nas listas de Cadastrados e Finalizados, cada código de projeto
   aparece uma vez. Fica a primeira ocorrência, na ordem do log.
5. **Pendências.** São os projetos que enviaram `_RELATORIOFINAL` no mês e continuam
   "Em execução", porque o usuário não alterou o status no OPEE. Não entram em nenhuma
   lista. O script confere os arquivos do relatório final enviados no mês:

   | Tipologia | Arquivos exigidos |
   |---|---|
   | Demais tipologias | 5: RELATORIOFINALPROJETO (.xml e .pdf), RELATORIOAUDITORIAPROJETO (.xml e .pdf), RELATORIOMEV (.pdf) |
   | Educacional e Gestão Energética Municipal | 4: os mesmos, sem o RELATORIOMEV |

## Saídas

O mês e o ano do nome dos arquivos vêm das datas do log (o mês mais frequente), e não do
nome do arquivo de entrada.

| Arquivo | Abas |
|---|---|
| `Projetos_Cadastrados_<Mes>_<Ano>.xlsx` | Projetos Mesclados, Resumo, Cadastrados, Pendências |
| `Projetos_Finalizados_<Mes>_<Ano>.xlsx` | Projetos Mesclados, Resumo, Projetos Finalizados, Pendências |

### Abas

- **Projetos Mesclados.** Resultado da mescla, com uma linha por registro do log. Colunas:
  Data, Distribuidora, Codigo do Projeto, Titulo do Projeto, Tipologia, Custo Total,
  RCB Global, Energia Economizada MWh/Ano, Demanda Retirada na Ponta KW, Status,
  Executado (Sim/Não) e Ação (Log Inclusão).
- **Resumo.** Quantidades de cada etapa:
  - registros do log;
  - registros descartados;
  - códigos coincidentes;
  - linhas mescladas;
  - propostas descartadas;
  - projetos da lista;
  - pendências;
  - critérios aplicados.
- **Cadastrados / Projetos Finalizados.** Um projeto por linha, com as mesmas colunas da
  aba Projetos Mesclados. Tem autofiltro e o **Total Geral** abaixo da tabela.
- **Pendências.** Um projeto por linha. Colunas:
  - Distribuidora, Código, Título, Tipologia, Status e Executado;
  - data do último envio no mês;
  - quantidade de arquivos exigidos e de enviados no mês;
  - lista dos arquivos enviados e dos faltantes no mês;
  - se houve nova versão da proposta no mês.

Arquivos com o mesmo nome na pasta de saída são substituídos.

## Exemplo: outubro/2026

| Indicador | Qtd. |
|---|---|
| Registros no Log de Inclusão | 831 |
| Registros sem código de projeto (descartados) | 286 |
| Linhas mescladas | 545 |
| Códigos de projeto distintos | 106 |
| Propostas descartadas (nova versão + relatório final no mês) | 2 |
| **Projetos cadastrados** | **52** |
| **Projetos finalizados** | **51** |
| **Pendências** | **2** (PE-06587-0031/2022 e PE-00369-2404/2024) |

## Limitações

- **Status.** O log não registra mudanças de status. O Status usado é o do Relatório por
  Empresa na data em que foi extraído. Por isso, convém extrair o relatório logo depois do
  fim do mês.
- **Arquivos de meses anteriores.** Um arquivo enviado em mês anterior não aparece no log
  do mês. Por isso, a lista de arquivos faltantes da aba Pendências vale só para o mês do
  log.
- **Um mês por execução.** Cada execução trata um Log de Inclusão. Para o boletim
  trimestral, rode o script uma vez para cada mês.
