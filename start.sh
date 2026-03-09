#!/bin/bash
# Script de inicialização para produção Linux

cd "$(dirname "$0")"

exec venv/bin/gunicorn app:app \
  --workers 2 \
  --bind 0.0.0.0:8742 \
  --timeout 120 \
  --access-logfile - \
  --error-logfile -
