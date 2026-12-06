# Análise de Campanhas de WhatsApp

Lê a exportação de uma campanha (`.xlsx`) e imprime um relatório de performance pronto para colar no WhatsApp. Substitui a revisão manual, planilha por planilha, por um comando.

English: [README.md](README.md)

## Problema

Campanhas de envio em massa geram uma planilha por disparo, e cada relatório de cliente era montado à mão. O formato de exportação é estável, então a análise pode ser automatizada.

Resultado relatado no fluxo original: cerca de 90% menos tempo para produzir o relatório de insights da campanha.

## O que é medido

Somente estes números são coletados. Nada além disso é afirmado.

| Métrica | Regra |
| --- | --- |
| Mensagens enviadas | Número de linhas da planilha |
| Mensagens respondidas | Linhas em que `Respondida` é igual a `sim`, após remover espaços e ignorar maiúsculas |
| Taxa de resposta | Respondidas dividido por enviadas, com duas casas |
| Distribuição por estado | Contagem de cada valor de `Estado`, célula vazia contada como `Desconhecido` |

## Exemplo de saída

```
📊 *Relatório de Análise de Campanha*

*Dados principais*
• Mensagens enviadas: *31*
• Mensagens respondidas: *8*
• Taxa de resposta: *25.81%*

*Distribuição por estado*
• Lida: *12*
• Respondida: *8*
• Entregue: *5*
• Não entregue: *3*
• Falha: *2*
• Desconhecido: *1*
```

Amostra completa: [docs/exemplo-relatorio.md](docs/exemplo-relatorio.md). O dado por trás dela é sintético: [examples/campanha-exemplo.xlsx](examples/campanha-exemplo.xlsx).

## Por que a saída é assim

O relatório é texto puro com marcação de WhatsApp, não um formato de arquivo. Isso é restrição de negócio, não atalho técnico.

* O analista termina a campanha e cola o resultado direto na conversa de WhatsApp com o cliente, então o relatório precisa ser legível como mensagem de chat.
* `*negrito*` e o marcador `•` são ênfase nativa do WhatsApp, o que mantém os números legíveis na tela do celular.
* A tabela de estados sai como bloco monoespaçado, ou como lista com marcador no outro ponto de entrada, porque alinhamento em colunas só sobrevive no WhatsApp dentro de bloco de código.
* Não existe saída em JSON, CSV, HTML, PDF ou painel. Ninguém no fluxo consome artefato legível por máquina, e uma etapa extra de exportação traria de volta o trabalho manual que o script elimina.
* O texto fica em português pelo mesmo motivo: quem lê é o cliente, não outro programa.

## Formato de entrada

Aba esperada, primeira do arquivo, com linha de cabeçalho:

| Coluna | Tipo | Usada na análise |
| --- | --- | --- |
| `ID` | inteiro | não |
| `Número` | texto (E.164 sem `+`) | não |
| `Dados extras` | texto | não |
| `Respondida` | `Sim` ou `Não` | sim |
| `Data do envio` | data e hora | não (disponível para métricas futuras) |
| `Data da resposta` | data e hora ou vazio | não (disponível para métricas futuras) |
| `Estado` | texto | sim |

`Respondida` e `Estado` são obrigatórias. Coluna ausente gera mensagem de erro em vez de traceback.

## Requisitos

* Python 3.13 ou superior
* [uv](https://docs.astral.sh/uv/)
* Dependências: `pandas`, `openpyxl`

## Como rodar

Existem dois pontos de entrada. Os dois compartilham a mesma lógica de análise.

Pergunta o caminho do arquivo:

```bash
uv run src/analysis_receiving_path.py
```

Caminho fixo `data/<campanha>.xlsx`:

```bash
mkdir -p data
cp examples/campanha-exemplo.xlsx data/Campanha-Novo-Livinho\ +\ Grupo.xlsx
uv run src/analysis.py
```

`data/` está no `.gitignore`, então o arquivo de exemplo precisa ser copiado para lá antes de rodar o script de caminho fixo.

## Estrutura do projeto

```
.
├── src/
│   ├── analysis.py                # ponto de entrada com caminho fixo
│   └── analysis_receiving_path.py # ponto de entrada que pergunta o caminho
├── examples/
│   └── campanha-exemplo.xlsx      # entrada sintética, segura para compartilhar
├── docs/
│   └── exemplo-relatorio.md       # saída de exemplo
├── pyproject.toml
└── uv.lock
```

## Limitações

* `analysis.py` fixa o caminho de entrada, o que amarra o script a um arquivo de campanha.
* Os dois pontos de entrada duplicam a lógica e já divergem no formato da tabela de estados.
* Sem testes.
* Tempo de resposta não é calculado, embora as duas colunas de data existam.
* Sem tratamento de linha duplicada ou número inválido.
* A saída é só em português, porque é colada na conversa com o cliente.

## Próximos passos

1. Extrair a análise para um módulo único e deixar os dois scripts como pontos de entrada finos.
2. Adicionar tempo de resposta (média e mediana) a partir das duas colunas de data.
3. Adicionar testes com uma planilha pequena de fixture.
4. Publicar a análise como serviço HTTP com custo por relatório.
