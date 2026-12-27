#!/usr/bin/env sh
# The public paper is fetched at test time rather than redistributed.
set -e
mkdir -p resources
curl -sSL --max-time 120 -o resources/paper.pdf https://arxiv.org/pdf/1706.03762
echo "downloaded resources/paper.pdf ($(wc -c < resources/paper.pdf) bytes)"
