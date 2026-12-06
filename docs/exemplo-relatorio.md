# Exemplo de relatório / Sample report

Saída real dos scripts sobre [examples/campanha-exemplo.xlsx](../examples/campanha-exemplo.xlsx), com dados sintéticos. Saída em português porque o relatório é colado na conversa com o cliente.

Output of the scripts over the synthetic file [examples/campanha-exemplo.xlsx](../examples/campanha-exemplo.xlsx). The report text stays in Portuguese because it is pasted into client conversations.

## Como reproduzir / How to reproduce

```bash
uv run src/analysis_receiving_path.py
# informe / enter: examples/campanha-exemplo.xlsx
```

## Saída / Output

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

## O que os números significam / Reading the numbers

| Linha / Line | Origem / Origin |
| --- | --- |
| Mensagens enviadas / Sent | 31 linhas de dados, sem o cabeçalho / 31 data rows, header excluded |
| Respondidas / Answered | 8 linhas com `Respondida = Sim` |
| Taxa de resposta / Response rate | 8 / 31 = 25.81% |
| Desconhecido / Unknown | 1 linha com `Estado` vazio / 1 row with empty `Estado` |

O script `src/analysis.py` usa a mesma base, mas imprime a tabela de estados como bloco de código monoespaçado, alinhado em colunas. A contagem é a mesma.

## Por que a saída é texto de WhatsApp / Why the output is WhatsApp text

O destino do relatório é a conversa de WhatsApp com o cliente. O texto é colado como mensagem, então a saída usa `*negrito*`, marcador `•` e bloco monoespaçado, que são marcações nativas do aplicativo. Não há saída em JSON, CSV, HTML, PDF ou painel porque nenhum consumidor do fluxo precisa de artefato legível por máquina, e exportar em outro formato exigiria uma etapa manual a mais, justamente o que o script remove. O texto permanece em português porque quem lê é o cliente.

The report is pasted into the client WhatsApp conversation, so the output uses the app's native markup: `*bold*`, `•` bullets and a monospaced block for the state table. No JSON, CSV, HTML, PDF or dashboard output exists because no one in the workflow consumes a machine-readable artifact, and any other export format would add a manual step and undo the automation.

The `src/analysis.py` script uses the same logic but prints the state table as a monospaced, column-aligned code block. Counts are identical.
