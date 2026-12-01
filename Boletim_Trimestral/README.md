# Boletim Trimestral – Projetos Cadastrados e Finalizados

A pasta tem três programas. Os dois primeiros são usados em sequência:

1. **Coleta mensal** (`Coleta_Iniciados_Finalizados.py`): roda uma vez por mês e gera as
   planilhas `Projetos_Cadastrados_<Mes>_<Ano>.xlsx` e `Projetos_Finalizados_<Mes>_<Ano>.xlsx`.
2. **Consolidação trimestral** (`Consolida_Trimestre.py`): junta as seis planilhas mensais
   do trimestre e gera `Boletim_Trimestral_<N>T_<Ano>.xlsx`. Veja a
   [seção própria](#consolidação-trimestral) mais abaixo.
3. **Projetos avaliados** (`Coleta_Projetos_Avaliados.py`): lê as Notas Técnicas e os
   Despachos do mês (PDF), confere um com o outro e gera `Projetos_Avaliados_<Mes>_<Ano>.xlsx`.
   Veja a [seção própria](#projetos-avaliados-notas-técnicas-e-despachos).

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `Boletim Trimestral.bat` | Abre a interface da coleta mensal no Windows (dois cliques) |
| `Interface_Boletim.py` | Interface gráfica da coleta mensal |
| `Coleta_Iniciados_Finalizados.py` | Processamento da coleta mensal. Também pode ser usado pela linha de comando |
| `Consolidacao Trimestral.bat` | Abre a interface da consolidação trimestral no Windows (dois cliques) |
| `Interface_Trimestre.py` | Interface gráfica da consolidação trimestral |
| `Consolida_Trimestre.py` | Processamento da consolidação trimestral. Também pode ser usado pela linha de comando |
| `Projetos Avaliados.bat` | Abre a interface de projetos avaliados no Windows (dois cliques) |
| `Interface_Avaliados.py` | Interface gráfica de projetos avaliados |
| `Coleta_Projetos_Avaliados.py` | Leitura das NTs e dos Despachos e montagem da planilha. Também pode ser usado pela linha de comando |
| `Equivalencias_Avaliados.xlsx` | Tabela editável de nomes padronizados de distribuidoras e de tipologias |
| `requirements.txt` | Bibliotecas Python necessárias (`pip install -r requirements.txt`) |

## Requisitos

- **Python 3.9 ou superior**, com o `tkinter`. No Windows, instale pelo site oficial
  (python.org) e marque a opção **"Add Python to PATH"**. O `tkinter` já vem junto.
- As bibliotecas estão listadas em **`requirements.txt`**: `pandas`, `openpyxl` e
  `pdfplumber`. Para instalar tudo de uma vez, abra o terminal nesta pasta e rode:

```bash
python -m pip install -r requirements.txt
```

Os três atalhos `.bat` fazem essa instalação sozinhos na primeira vez: `Boletim Trimestral.bat`,
`Consolidacao Trimestral.bat` e `Projetos Avaliados.bat`. Eles também avisam se o Python
não estiver instalado.

## Coleta mensal

O script `Coleta_Iniciados_Finalizados.py` cruza o **Log de Inclusão** de um mês com o
**Relatório por Empresa** do OPEE. O resultado são dois arquivos Excel: um com os projetos
**iniciados (cadastrados)** no mês e outro com os **finalizados**. Os dois trazem também
as **pendências**, que são projetos com relatório final enviado e status ainda não alterado.

### Entradas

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

### Uso

#### Interface gráfica (recomendado)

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

#### Linha de comando

```bash
python Coleta_Iniciados_Finalizados.py Log_Inclusao_Outubro.xlsx Relatorio_Por_Empresa.xlsx
```

```bash
python Coleta_Iniciados_Finalizados.py Log_Inclusao_Outubro.xlsx Relatorio_Por_Empresa.xlsx --saida PASTA
```

Se `--saida` não for informado, os arquivos são gravados na pasta do Log. Rodar
`Coleta_Iniciados_Finalizados.py` sem argumentos abre a interface gráfica.

### Regras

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

### Saídas

O mês e o ano do nome dos arquivos vêm das datas do log (o mês mais frequente), e não do
nome do arquivo de entrada.

| Arquivo | Abas |
|---|---|
| `Projetos_Cadastrados_<Mes>_<Ano>.xlsx` | Projetos Mesclados, Resumo, Cadastrados, Pendências |
| `Projetos_Finalizados_<Mes>_<Ano>.xlsx` | Projetos Mesclados, Resumo, Projetos Finalizados, Pendências |

#### Abas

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

### Exemplo: outubro/2026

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

### Limitações

- **Status.** O log não registra mudanças de status. O Status usado é o do Relatório por
  Empresa na data em que foi extraído. Por isso, convém extrair o relatório logo depois do
  fim do mês.
- **Arquivos de meses anteriores.** Um arquivo enviado em mês anterior não aparece no log
  do mês. Por isso, a lista de arquivos faltantes da aba Pendências vale só para o mês do
  log.
- **Um mês por execução.** Cada execução trata um Log de Inclusão. Para o boletim
  trimestral, rode o script uma vez para cada mês.

## Consolidação trimestral

O programa `Consolida_Trimestre.py` junta as seis planilhas mensais do trimestre
(Cadastrados e Finalizados de cada mês) numa única planilha Excel, no formato dos
infográficos do boletim.

### Uso

Dê dois cliques em **`Consolidacao Trimestral.bat`**. Também é possível abrir pelo terminal:

```bash
python Interface_Trimestre.py
```

A janela explica o que o programa faz e pede dois passos:

1. **Inclua as seis planilhas mensais.** Use *Adicionar planilhas…*, para escolher os
   arquivos, ou *Adicionar pasta…*, para incluir todos os `Projetos_Cadastrados_…` e
   `Projetos_Finalizados_…` de uma pasta.
   - O tipo de cada arquivo é reconhecido pela aba (`Cadastrados` ou `Projetos Finalizados`).
   - O mês é reconhecido pelas datas.
   - A lista mostra mês, tipo e quantidade de projetos de cada arquivo, e avisa se falta
     algum mês ou tipo.
2. **Escolha onde guardar o arquivo do trimestre.** Por padrão, a pasta das planilhas.

Clique em **Gerar planilha do trimestre**. O quadro *Resultado* mostra os totais, as
pendências e o caminho do arquivo. Os botões **Abrir planilha** e **Abrir pasta de saída**
abrem o resultado.

Pela linha de comando, informe os arquivos ou uma pasta:

```bash
python Consolida_Trimestre.py PASTA_COM_AS_PLANILHAS --saida PASTA
```

```bash
python Consolida_Trimestre.py Projetos_Cadastrados_Outubro_2026.xlsx Projetos_Finalizados_Outubro_2026.xlsx ... --saida PASTA
```

Rodar `Consolida_Trimestre.py` sem argumentos abre a interface gráfica.

### Regras

1. **Projeto repetido entre meses.** Na mesma lista, um projeto conta uma vez só, no
   primeiro mês em que apareceu. As repetições removidas ficam registradas na aba Controle.
2. **Cadastrado e finalizado no mesmo trimestre.** O projeto conta nas duas listas.
3. **Pendências.** Ficam só as que continuam sem solução no fim do trimestre. Uma pendência
   sai da lista se o projeto entrou como finalizado em qualquer mês do trimestre. Se o
   projeto ficou pendente em mais de um mês, vale a informação do último mês.
4. **Validações.** O programa recusa:
   - arquivos que não são planilhas mensais do boletim;
   - duas planilhas do mesmo tipo e mês;
   - meses de trimestres diferentes.

   Se faltar algum mês ou tipo, a planilha é gerada mesmo assim, e o aviso aparece no Resumo.

### Saída: `Boletim_Trimestral_<N>T_<Ano>.xlsx`

| Aba | Conteúdo |
|---|---|
| **Resumo** | Para Cadastrados e Finalizados, por mês e no trimestre: quantidade, investimento ou custo (R$), energia (MWh/ano), demanda (kW) e custo agregado (R$/MWh e R$/kW). Também traz as pendências em aberto, as regras e os avisos |
| **Cadastrados** | Data, Mês, Código do Projeto, Agente, Título, Tipologia, Investimento Previsto, RCB Global, Energia, Demanda e R$/MWh.ano (fórmula), no formato do infográfico. Abaixo, a linha **SOMA** e o bloco de custo agregado |
| **Finalizados** | Data, Mês, Código do Projeto, Agente, Título, Tipologia, Energia, Demanda, Custo Total e RCB Global, no formato do infográfico. Abaixo, a linha **SOMA** e o bloco de custo agregado |
| **Por Distribuidora** | Para Cadastrados e Finalizados: quantidade, custo, energia, demanda e R$/MWh por agente, do maior para o menor número de projetos, com Total Geral |
| **Por Tipologia** | As mesmas colunas, por tipologia, em ordem alfabética, com Total Geral |
| **Pendências** | Pendências não resolvidas, com o mês e os arquivos faltantes |
| **Controle** | Arquivos lidos (tipo, mês e quantidade), pendências resolvidas e duplicidades removidas |

- As linhas SOMA, o custo agregado e a coluna R$/MWh.ano são **fórmulas do Excel**.
  Por isso, os valores se ajustam se você editar a planilha.
- As tabelas por distribuidora e por tipologia são **valores fixos**, e não tabelas
  dinâmicas.


## Projetos avaliados (Notas Técnicas e Despachos)

O script `Coleta_Projetos_Avaliados.py` lê duas pastas de PDFs, uma de **Notas Técnicas**
e outra de **Despachos**, e monta a planilha `Projetos_Avaliados_<Mes>_<Ano>.xlsx`, no
formato da planilha de projetos avaliados usada no boletim.

### Uso

Dê dois cliques em **`Projetos Avaliados.bat`** e siga os passos da tela:

1. escolha a pasta das Notas Técnicas;
2. escolha a pasta dos Despachos;
3. escolha onde guardar a planilha. Por padrão, é a pasta acima da pasta das NTs.

Subpastas também são lidas. Pela linha de comando:

```bash
python Coleta_Projetos_Avaliados.py "C:\PEE\Novembro\NT" "C:\PEE\Novembro\Despachos" "C:\PEE\Novembro"
```

### Verificações antes de processar

Antes de ler os PDFs, o programa olha a primeira página de cada um e identifica se é
**Nota Técnica** ("NOTA TÉCNICA Nº…") ou **Despacho** ("DESPACHO Nº…"). Assim ele detecta
erros na escolha das pastas:

| Situação | O que acontece |
|---|---|
| Pasta não existe ou não foi escolhida | Para e avisa |
| A mesma pasta nos passos 1 e 2, ou uma pasta dentro da outra | Para e avisa. As subpastas também são lidas, então os documentos se misturariam |
| Pasta de NTs sem nenhum PDF | Para e avisa |
| Pasta de NTs sem nenhuma NT | Para, diz o que encontrou (ex.: "5 Despachos") e sugere que foi escolhida a pasta de Despachos |
| Pasta de Despachos só com NTs | Para e sugere que foi escolhida uma pasta de NTs |
| Pastas trocadas (NTs na pasta de Despachos e vice-versa) | Para e pede para trocar os passos 1 e 2 |
| Pasta de Despachos vazia ou sem Despachos | **Pergunta** se quer gerar a planilha mesmo assim, sem a conferência. Na linha de comando, use `--sem-despachos` |
| Um Despacho na pasta de NTs (ou o contrário), PDF digitalizado ou outro documento (ex.: ofício) | O arquivo é **ignorado**, e o aviso aparece na tela e na aba Controle |
| Planilha de saída aberta no Excel | Avisa para fechar o arquivo e tentar de novo |

### O que é lido das Notas Técnicas

| Campo | De onde vem |
|---|---|
| Nota Técnica | "NOTA TÉCNICA Nº 963/2026-STE/ANEEL" |
| Nº do Processo | "Referência: 48500.033412/2026-69" |
| Nº SEI | Rodapé "SEI nº 0507582" (ou o nome do arquivo) |
| Analista | Assinatura eletrônica do Especialista em Regulação; sem ela, o bloco de assinatura ou o nome do arquivo |
| Mês de Avaliação | Mês da **última assinatura** eletrônica da NT |
| Código do Projeto | Padronizado como `PE-00000-0000/AAAA`. Aceita `PE-00032-0012-2018` e código quebrado em duas linhas |
| Distribuidora | Pelo **código do agente**, os 5 dígitos do código do projeto (`PE-00037-…` → Equatorial MA). Sem código, pelo nome no arquivo ou no texto |
| Tipologia, Energia, Demanda, RCB, Parecer | Da **Tabela 1 (resumo)**, quando a NT tem uma. Senão, do texto (veja abaixo) |
| Valor Aprovado | Coluna "Reconhecido" da tabela de valores, por projeto. Numa NT de um projeto só, vale o Total ou a frase "recomenda-se o reconhecimento do valor de R$…" |

Nas NTs em **texto corrido**:

- **Energia e demanda** são procuradas primeiro na seção **BENEFÍCIOS**. Vale a primeira
  menção entre as formas usadas pelos analistas: "economia… X MWh", "energia economizada…
  X MWh", "X MWh/ano de energia economizada", "demanda… X kW" e "X kW de redução de
  demanda". Se nenhuma aparecer, vale o primeiro valor em MWh ou kW da seção;
- **Tipologia**: "classificada como…", "enquadra-se na tipologia…", "à tipologia…";
- **RCB**: o RCB "global", "total" ou "do projeto". O RCB de um uso final isolado, como
  "RCB dos Sistemas de Iluminação", é ignorado;
- **Parecer**: o conceito final, ou seja, a última menção na seção de conclusão.

O programa confere se a soma dos projetos bate com o Total da NT. Um campo não encontrado
vira um aviso na aba **Controle**, para conferir manualmente.

### Tipo de NT

| Tipo | Como é reconhecido | Aba |
|---|---|---|
| Avaliação final | Os demais casos | **Avaliados PEE – (mês)** |
| Revisão | Assunto "Revisão do Parecer…", "manifestação" no início da NT ou `MANIFESTA` no nome do arquivo | **Revisões** |
| Projeto piloto | "Piloto" ou "Avaliação Inicial" no assunto ou no nome do arquivo | **Pilotos**. O valor é o **Valor Previsto** (custo total estimado), não o aprovado |
| Outros (fora do padrão) | "Recurso" no assunto ou no nome do arquivo, ou NT sem nenhum código de projeto | **Outros**, com assunto, conceito, processo, analista, SEI e o motivo |

**Documento repetido.** Se a mesma NT (mesmo número e ano) ou o mesmo Despacho estiver em
dois arquivos, por exemplo uma cópia salva do SEI com o nome "Sistema Único de Processo
Eletrônico…", ele entra uma única vez. Fica o arquivo de nome padrão ("Nota…"/"Despacho…"),
e o outro aparece no **Controle** como "Repetido – ignorado".

### Conferência com os Despachos

De cada Despacho são lidos número, data, processo, proponente e valor reconhecido e glosado
de cada projeto. O valor vem da tabela do Despacho; num Despacho de um projeto só, vale
o valor total.

Cada projeto da NT é ligado ao Despacho que tem o **mesmo código de projeto**. Quando dois
Despachos citam o mesmo código, vale o do mesmo processo da NT e, depois, o mais recente.
A conferência verifica:

- **Valor**: o valor da NT é igual ao do Despacho, com tolerância de R$ 0,01. Se o
  Despacho não traz valor por projeto, a soma da NT é comparada com o total do Despacho;
- **Distribuidora**: a proponente escrita no Despacho é a mesma distribuidora da NT,
  usando a tabela de equivalências. Assim, "Equatorial Maranhão…" e "CEMAR" contam como a
  mesma empresa;
- **Código**: o código que está no Despacho e em nenhuma NT; o código da NT que falta no
  Despacho dos demais projetos dessa NT (por exemplo, um dígito trocado); e o Despacho sem
  nenhuma NT correspondente;
- **Processo**: o processo citado no Despacho é diferente do processo da NT.

**Aprovado parcialmente ou reprovado.** Só é emitido Despacho para projeto aprovado. Quando
o parecer da avaliação é *Aprovado parcialmente* ou *Reprovado*, a distribuidora se
manifesta, sai uma NT de revisão, que vai para a aba Revisões, e só então um novo Despacho,
que é conferido com essa NT de revisão. Por isso, esse projeto entra na aba de avaliados
com o **conceito final da NT** ("Aprovado parcialmente" ou "Reprovado") no campo Despacho,
sem divergência. O conceito final é a última menção na seção de conclusão da NT.

O resultado aparece na coluna **Conferência com Despacho**: `OK`, `Sem Despacho`,
`Aguardando manifestação` ou o problema encontrado. As linhas com divergência ficam em **vermelho**, e as linhas sem
Despacho ou aguardando manifestação em **cinza**. É comum a NT sair antes do Despacho.

### Saída: `Projetos_Avaliados_<Mes>_<Ano>.xlsx`

O mês do nome do arquivo é o mês mais frequente entre as últimas assinaturas das NTs.

| Aba | Conteúdo |
|---|---|
| **Avaliados PEE – (mês)** | Nota Técnica, Despacho, Mês de Avaliação, Distribuidora, Código do Projeto, Tipologia, Energia, Demanda, Valor Aprovado, Custo de Energia Evitada (fórmula `Valor/Energia`), Nº do Processo, **RCB, Parecer, Analista, Nº SEI** e Conferência com Despacho. Abaixo, a linha **SOMA** e a contagem de projetos por Despacho |
| **Revisões** | Arquivo, Mês de Avaliação, Código do Projeto, Distribuidora e Valor Aprovado, como na planilha de exemplo. Depois, Despacho, processo, parecer, analista, SEI e conferência |
| **Pilotos** | Mesmo formato da aba Revisões, com **Valor Previsto**. Depois, título, tipologia, energia e demanda previstas, RCB, parecer, processo, analista e SEI |
| **Outros** | NTs fora do padrão (recursos, NT sem código de projeto…): assunto, conceito, valor, processo, analista, SEI e motivo |
| **Despachos** | Um projeto por linha: Despacho, data, proponente, distribuidora, processo, código, valores reconhecido e glosado, e a NT correspondente |
| **Divergências** | Tudo que não bateu entre NT e Despacho, com o valor de cada lado |
| **Resumo** | Avaliações novas, projetos, valor aprovado, revisões, pilotos, Despachos, projetos sem Despacho e divergências |
| **Controle** | Cada PDF lido, com o tipo identificado, o mês e os avisos. Lista também as tipologias não reconhecidas |

### Tabela de equivalências (`Equivalencias_Avaliados.xlsx`)

O programa cria a tabela com os valores iniciais se ela não existir. Quando uma versão nova
do programa traz distribuidoras novas, elas são **acrescentadas ao final** da tabela que
você já tem, sem alterar nem apagar as suas linhas. Para abrir, use o
botão **Editar equivalências** na interface.

- **Distribuidoras**: Código do Agente, Nome Padrão e Outros nomes e siglas, separados
  por `;`. Quando uma distribuidora mudar de nome, troque só o **Nome Padrão**. O nome
  antigo pode ir para "Outros nomes", para continuar sendo reconhecido nos Despachos.
- **Tipologias**: regras "texto na NT contém → tipologia padrão", testadas de cima para
  baixo. Por exemplo, "Residencial Baixa Renda / Sem Fins Lucrativos" vira **Baixa Renda**,
  e "Comercial e Serviços" vira **Comércio & Serviços**, como nos infográficos.
- A distribuidora sem cadastro e a tipologia não reconhecida aparecem na aba **Controle**.

### Limitações

- O PDF precisa ter **texto**. Um PDF digitalizado (imagem) é listado no Controle como
  não lido.
- Nas NTs em texto corrido, que não têm tabela-resumo, os dados saem de frases escritas
  pelo analista. Uma redação muito diferente pode não ser reconhecida. Nesse caso, o
  campo fica vazio e o aviso aparece no Controle.
- A NT de piloto sem assinatura eletrônica no PDF recebe o mês de referência da planilha.
