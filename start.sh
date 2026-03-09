#!/bin/bash
# Script de inicialização para produção Linux

cd "$(dirname "$0")"

# Inicia com gunicorn: 2 workers, porta 5000
exec gunicorn app:app \
  --workers 2 \
  --bind 0.0.0.0:8742 \
  --timeout 120 \
  --access-logfile - \
  --error-logfile -
