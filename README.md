# Formatador de Planilha — Conversor de Relatórios SpreadsheetML
Aplicação desktop em **Python + Tkinter** que converte relatórios exportados no formato legado **SpreadsheetML (.xls XML)** em planilhas `.xlsx` limpas e formatadas, prontas para análise.

## Funcionalidades

- Leitura e parsing de arquivos SpreadsheetML via `xml.etree.ElementTree`, sem dependência de bibliotecas externas para o parsing
- Identificação automática da linha de cabeçalho ("Serviço - Descrição") e dos períodos/sub-colunas (Produzido, Custo, Comprado, Desvio), independentemente de deslocamentos de coluna causados por células mescladas
- Conversão robusta de números em formato brasileiro (`2.283.428,01`) para float, tratando também valores já no padrão americano
- Interface gráfica com barra de progresso e status em tempo real, processamento em thread separada
- Também pode ser executado em **modo console**, passando o caminho do arquivo como argumento (`python formatador_planilha.py arquivo.xls`)
- Abertura automática do arquivo resultante ao final do processamento

## Tecnologias

- Python 3
- Tkinter + ttk (interface gráfica com tema customizado)
- xml.etree.ElementTree (parsing de SpreadsheetML)
- threading + queue (processamento assíncrono sem travar a interface)

## Destaques técnicos

O parser não assume posições fixas de coluna: ele localiza dinamicamente onde estão as colunas de "Seção", "Código" e "Descrição" observando onde os dados realmente aparecem nas linhas, já que células vazias somem do XML e não podem ser contadas por posição. Isso torna a ferramenta resiliente a variações no layout do relatório de origem.
