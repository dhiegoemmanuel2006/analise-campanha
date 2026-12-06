# WhatsApp Campaign Analysis

Reads a campaign export (`.xlsx`) and prints a WhatsApp-ready performance report. Built to replace a manual, spreadsheet-by-spreadsheet review with a single command.

Português: [README.pt-BR.md](README.pt-BR.md)

## Problem

Bulk WhatsApp campaigns produce one spreadsheet per send, and every client report was assembled by hand. The export format is stable, so the analysis can be scripted.

Reported result in the original workflow: about 90% less time to produce a campaign insight report.

## What it measures

Only these numbers are collected. Nothing else is claimed.

| Metric | Rule |
| --- | --- |
| Messages sent | Number of rows in the spreadsheet |
| Messages answered | Rows where `Respondida` equals `sim`, compared after trimming and case folding |
| Response rate | Answered divided by sent, two decimals |
| Distribution by state | Count of each `Estado` value, empty cells counted as `Desconhecido` |

## Example output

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

Full sample: [docs/exemplo-relatorio.md](docs/exemplo-relatorio.md). The data behind it is synthetic: [examples/campanha-exemplo.xlsx](examples/campanha-exemplo.xlsx).

## Why the output looks like this

The report is plain text with WhatsApp markup, not a file format. That is a business constraint, not a technical shortcut.

* The analyst finishes the campaign and pastes the result straight into the WhatsApp conversation with the client, so the report has to be legible as a chat message.
* `*bold*` and the bullet `•` are native WhatsApp emphasis, which keeps the numbers readable on a phone screen.
* The state table is a monospaced block, or a bullet list in the other entry point, because column alignment only survives in WhatsApp inside a code block.
* No JSON, CSV, HTML, PDF or dashboard output exists. Nobody in the workflow consumes a machine-readable artifact, and an extra export step would reintroduce the manual work the script removes.
* The text stays in Portuguese for the same reason: it is read by the client, not by another program.

## Input format

Expected sheet, first sheet of the file, with header row:

| Column | Type | Used by the analysis |
| --- | --- | --- |
| `ID` | integer | no |
| `Número` | string (E.164 without `+`) | no |
| `Dados extras` | string | no |
| `Respondida` | `Sim` or `Não` | yes |
| `Data do envio` | datetime | no (available for future metrics) |
| `Data da resposta` | datetime or empty | no (available for future metrics) |
| `Estado` | string | yes |

`Respondida` and `Estado` are required. Missing columns produce an error message instead of a traceback.

## Requirements

* Python 3.13 or newer
* [uv](https://docs.astral.sh/uv/)
* Dependencies: `pandas`, `openpyxl`

## How to run

Two entry points exist today. They share the same analysis logic.

Prompt for the file path:

```bash
uv run src/analysis_receiving_path.py
```

Hardcoded path `data/<campaign>.xlsx`:

```bash
mkdir -p data
cp examples/campanha-exemplo.xlsx data/Campanha-Novo-Livinho\ +\ Grupo.xlsx
uv run src/analysis.py
```

`data/` is ignored by Git, so the example file must be copied there before the hardcoded script runs.

## Project structure

```
.
├── src/
│   ├── analysis.py                # entry point with fixed input path
│   └── analysis_receiving_path.py # entry point that prompts for the path
├── examples/
│   └── campanha-exemplo.xlsx      # synthetic input, safe to share
├── docs/
│   └── exemplo-relatorio.md       # sample output
├── pyproject.toml
└── uv.lock
```

## Limitations

* `analysis.py` hardcodes the input path, which ties it to one campaign file.
* The two entry points duplicate the analysis logic and already diverge in how the state table is formatted.
* No tests.
* Response time is not computed, even though both date columns are present.
* No handling of duplicate rows or invalid phone numbers.
* Output is Portuguese only, because it is pasted into client conversations.

## Next steps

1. Extract the analysis into one module and keep the two scripts as thin entry points.
2. Add response time (mean and median) from the two date columns.
3. Add tests with a small fixture spreadsheet.
4. Ship the analysis as an HTTP service with a cost per report.
