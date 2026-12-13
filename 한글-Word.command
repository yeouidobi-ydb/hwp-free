#!/bin/zsh
cd -- "${0:A:h}" || exit 1
if [[ ! -x .venv/bin/python ]]; then
  echo 'README의 macOS 설치 절차에 따라 .venv를 먼저 만들어 주세요.'
  exit 1
fi
exec .venv/bin/python scripts/mac_convert.py
