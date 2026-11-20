#!/bin/bash
# Run the KSEI cash-dividend fallback updater with its verified interpreter.
set -euo pipefail

exec env PYTHONPATH="" /Users/mitbal/miniconda3/bin/python3 \
  /Users/mitbal/workspace/daguerreo-data/automation/idx-dividend-sync/ksei_dividend_sync.py \
  --repo /Users/mitbal/workspace/daguerreo-data \
  "$@"
