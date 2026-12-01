# Boletim Trimestral – Coleta de Projetos Iniciados e Finalizados

O script `Coleta_Iniciados_Finalizados.py` cruza o **Log de Inclusão** do mês com o
**Relatório por Empresa** do OPEE. O resultado são dois arquivos Excel: um com os projetos
iniciados (cadastrados) e outro com os finalizados.

## Requisitos

```bash
pip install pandas openpyxl
```

## Uso

```bash
python Coleta_Iniciados_Finalizados.py
```

Sem argumentos, o script abre uma janela para escolher o Log e depois outra para o Relatório.

```bash
python Coleta_Iniciados_Finalizados.py Log_Inclusao_Outubro.xlsx Relatorio_Por_Empresa.xlsx --saida PASTA
```

Se `--saida` não for informado, os arquivos são gravados na pasta do Log.

## Regras

1. Os registros do log sem código de projeto são descartados. São registros de
   Chamadas Públicas, anexos e tipologias elegíveis.
2. O log é mesclado com o relatório pelo código do projeto. Da coluna do log ficam
   **Data** e **Ação**. Os demais campos vêm do relatório.
3. A classificação usa o nome do arquivo que aparece na coluna Ação e o Status do
   projeto no Relatório por Empresa:
   - **Iniciados**: o nome contém `_PROJETO_` e o Status é "Em execução"
   - **Finalizados**: o nome contém `_RELATORIOFINAL` e o Status é
     "Aguardando definição de avaliadores"

   O Status resolve o caso de projetos que, no mesmo mês, enviaram uma nova versão do
   arquivo de projeto e também o relatório final. Projetos com outros Status não entram
   em nenhuma das listas.
4. As duplicidades são eliminadas pelo código do projeto. Fica a primeira ocorrência,
   na ordem do log.

## Saídas

O mês e o ano do nome dos arquivos são obtidos das datas do log.

| Arquivo | Abas |
|---|---|
| `Projetos_Cadastrados_<Mes>_<Ano>.xlsx` | Projetos Mesclados, Resumo, Cadastrados |
| `Projetos_Finalizados_<Mes>_<Ano>.xlsx` | Projetos Mesclados, Resumo, Projetos Finalizados |
