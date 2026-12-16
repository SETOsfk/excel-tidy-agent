# excel-tidy-agent

A small local LLM (via [Ollama](https://ollama.com)) reads a messy Turkish Excel sheet and writes a **cleaning plan**; plain Python applies the plan and checks it. The model never edits the data itself, and nothing leaves the machine.

**Who it is for:** anyone who receives Turkish Excel reports with title lines, split headers, `(TL)` rows and `1.234,56 TL` numbers, and needs a clean table without sending the file to the cloud.

> Why local: company spreadsheets (payroll, budgets, customer lists) often cannot be sent to a cloud API under KVKK/GDPR rules.

## Results (frozen hold-out, 30 files)

| Method | Exact files (of 30) | Mean cell accuracy | Seconds/file |
|---|---|---|---|
| naive pandas (`read_excel`) | 0 | 0.026 | 0.0 |
| Rule baseline (heuristic) | 16 | 0.586 | 0.0 |
| qwen3:8b, no retry | 20 | 0.709 | 29.7 |
| qwen3:8b, with retry | 20 | 0.709 | 30.1 |
| qwen3:4b, no retry | 17 | 0.616 | 15.5 |
| qwen3:4b, with retry | 17 | 0.616 | 15.5 |
| gemma3:4b, no retry | 9 | 0.509 | 35.7 |
| gemma3:4b, with retry | 10 | 0.509 | 48.0 |
| llama3.2:3b, no retry | 1 | 0.113 | 17.7 |
| llama3.2:3b, with retry | 2 | 0.123 | 34.5 |
| Oracle (plan from answer key) | 30 | 1.000 | 0.0 |

![Files cleaned exactly right on the hold-out set](docs/holdout.png)

- **Rule baseline:** header = first all-text row with the most cells; table ends at the last half-full row; types guessed by trying the parsers.
- **Oracle:** the plan built from the answer key. It scores 30/30, so every miss below comes from the plan, not from the parsers.
- **Retry:** if the plan breaks a check (values that don't parse, a name not in the header, wrong column count), the model gets the errors and one more try.

- **qwen3:8b** was the best model: 20/30 exact vs 16/30 for the rule baseline. The gap is **not significant** (exact McNemar p = 0.219; 5 files only the model got right, 1 only the baseline got right).
- **Retry did not help** on hold-out: qwen3:8b scored 20/30 with and without it (p = 1.000), and qwen3:4b 17/30 both ways. gemma3:4b and llama3.2:3b each gained one file.
- **Speed vs accuracy:** qwen3:4b was about twice as fast as qwen3:8b (15.5 vs 30.1 s/file) and reached 17/30, about the same as the rule baseline (p = 1.000). The rule baseline runs in well under a second.
- **llama3.2:3b failed** at the task (2/30 exact, cell accuracy 0.123; significantly worse than the baseline, p < 0.001). gemma3:4b reached 10/30 (vs baseline p = 0.109, not significant).
- **Main error of qwen3:8b:** in 7 of its 10 misses it kept the units row such as `(TL)` as a data row; 2 more were headers split over two rows.

## What makes the sheets messy

Each file is generated from a clean table (sales, payroll, budget, yearly costs, exam scores) with random mess on top: title and date lines, blank rows, a group header row, a header split over two rows, a units row such as `(TL)`, a table that starts in column B or C, Turkish numbers (`1.234,56 TL`), `%12,5`, dates as `15.12.2026` or `15 Aralık 2026`, `-` for missing values, a `TOPLAM` row and footnotes.
`dev` (20 files, seed 1) was used while writing the prompt; `holdout` (30 files, seed 2) was generated once and not looked at until the final runs.

## How it works

```
messy.xlsx ─► openpyxl grid ─► text preview ─► LLM (JSON schema) ─► plan
                                                                     │
clean.csv ◄─ pandas ◄─ parse numbers/dates/percents ◄─ checks ◄──────┘
                                         └── errors ─► one retry
```

The plan holds `header_row`, `last_data_row`, `first_col`, `last_col`, `drop_keywords`, `skip_rows` and one `{name, type}` per column (`text`, `number`, `date`, `percent`). Ollama's structured output forces the model to return valid JSON.

## Run it

```bash
pip install -r requirements.txt
ollama pull qwen3:8b
python agent.py my_sheet.xlsx -m qwen3:8b          # writes my_sheet.clean.csv
./run_all.sh qwen3:8b qwen3:4b                      # full benchmark
python stats.py results/holdout_llm_qwen3-8b.json results/holdout_heuristic.json
```

Measured on a MacBook (Apple Silicon, 16 GB RAM), temperature 0, one run per setting.

## Limits

- The sheets are synthetic. Real spreadsheets have more kinds of mess (several tables per sheet, merged cells, pivot layouts); this benchmark only covers the ones listed above.
- One sheet per file and one table per sheet.
- 30 hold-out files is small; see the p-values before reading too much into small gaps.
- The number parser assumes Turkish format when a comma is present.
