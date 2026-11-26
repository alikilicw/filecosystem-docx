#!/bin/sh
# Runs a command in the benchmark image with the source and bench/work mounted:
#   bench/run.sh python bench/corpus.py /work/corpus
#   bench/run.sh python bench/score.py /work/runs/NAME --baseline /work/runs/base/score.json
# Real documents to score go in bench/work/real/ (not committed).
here=$(cd "$(dirname "$0")/.." && pwd -W 2>/dev/null || pwd)
MSYS_NO_PATHCONV=1 exec docker run --rm -v "$here:/src" -v "$here/bench/work:/work" docx-bench "$@"
