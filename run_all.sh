#!/bin/bash
# Full benchmark on a machine with Ollama. Usage: ./run_all.sh [models...]
set -e
MODELS=${@:-"qwen3:4b llama3.2:3b gemma3:4b"}
python3 make_bench.py
for s in dev holdout; do for m in naive heuristic oracle; do python3 evaluate.py --split $s --method $m; done; done
for model in $MODELS; do
  ollama pull $model
  for s in dev holdout; do
    python3 evaluate.py --split $s --method llm -m $model --no-retry
    python3 evaluate.py --split $s --method llm -m $model
  done
done
python3 report.py | tee results/README_table.md
