#!/usr/bin/env sh
# The public paper is fetched at test time rather than redistributed.
set -e
mkdir -p resources
UA="weekly-skill-ci (https://github.com/yky1427789279-glitch/weekly-skill-paper-to-deck)"
ok=0
for url in https://arxiv.org/pdf/1706.03762 https://export.arxiv.org/pdf/1706.03762; do
  if curl -sSL --retry 3 --retry-delay 5 --max-time 180 -A "$UA" -o resources/paper.pdf "$url" \
     && head -c 5 resources/paper.pdf | grep -q PDF; then
    ok=1
    break
  fi
  echo "fetch failed from $url, trying next mirror"
done
if [ "$ok" != 1 ]; then
  echo "could not download the public paper"
  exit 1
fi
echo "downloaded resources/paper.pdf ($(wc -c < resources/paper.pdf) bytes)"
