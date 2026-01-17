#!/usr/bin/env bash
set -euo pipefail

IMAGE_NAME="medical-expense-form-generator"
IMAGE_TAG="latest"

if [ -z "${OPENAI_API_KEY:-}" ]; then
  echo "ERROR: OPENAI_API_KEY is not set"
  echo "Run: export OPENAI_API_KEY=\"sk-...\""
  exit 1
fi

mkdir -p receipts output

docker run --rm \
  -e OPENAI_API_KEY="$OPENAI_API_KEY" \
  -e DEBUG=1 \
  -v "$(pwd)/receipts:/app/receipts:ro" \
  -v "$(pwd)/output:/app/output" \
  -v "$(pwd)/debug:/app/debug" \
  medical-expense-form-generator