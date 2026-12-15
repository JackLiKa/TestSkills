#!/usr/bin/env bash
set -euo pipefail

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
RUN="$REPO_DIR/test-acceptance-docs/run.sh"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT

echo "== 1. 模板生成 =="
"$RUN" --template > "$TMP/template.json"
"$RUN" "$TMP/template.json" --out "$TMP/template-out"
"$RUN" --verify "$TMP/template-out"

echo "== 2. 示例生成 =="
"$RUN" "$REPO_DIR/examples/sample-spec.json" --out "$TMP/sample-out"
"$RUN" --verify "$TMP/sample-out"

echo "== 3. 校验应能拦截不一致 =="
cp -R "$TMP/sample-out" "$TMP/bad-out"
"$REPO_DIR/test-acceptance-docs/.venv/bin/python" - "$TMP/bad-out" <<'PY'
import sys, pathlib
from openpyxl import load_workbook
out = pathlib.Path(sys.argv[1])
wb = load_workbook(next(out.glob("*测试用例.xlsx")))
wb["测试用例"]["K2"] = "不通过"
wb.save(next(out.glob("*测试用例.xlsx")))
PY
if "$RUN" --verify "$TMP/bad-out" >/dev/null 2>&1; then
  echo "[ERROR] 校验未拦截被改动的用例表"
  exit 1
fi
echo "[OK] 不一致场景已被正确拦截"

echo "== 4. 全部通过 =="
echo "[PASS] smoke tests"
