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

echo "== 4. 数据质量门禁应拦截缺步骤/占位/路径名称 =="
"$REPO_DIR/test-acceptance-docs/.venv/bin/python" - "$REPO_DIR/examples/sample-spec.json" "$TMP/bad-spec.json" <<'PY'
import json, sys
spec = json.load(open(sys.argv[1], encoding="utf-8"))
cases = spec["modules"][0]["cases"]
cases[0]["steps"] = ""
cases[1]["steps"] = "https://example.com/orders"
cases[2]["name"] = "/en/orders desktop"
cases[3]["expected"] = "按页面操作后得到预期行为"
json.dump(spec, open(sys.argv[2], "w", encoding="utf-8"), ensure_ascii=False)
PY
if "$RUN" "$TMP/bad-spec.json" --out "$TMP/bad-spec-out" >/dev/null 2>&1; then
  echo "[ERROR] 未拦截数据不完整的 spec"
  exit 1
fi
echo "[OK] 缺步骤 / 纯URL步骤 / 路径名称 / 占位预期 均被拦截"

echo "== 5. --verify 应能拦截手改造成的空步骤 =="
cp -R "$TMP/sample-out" "$TMP/empty-step-out"
"$REPO_DIR/test-acceptance-docs/.venv/bin/python" - "$TMP/empty-step-out" <<'PY'
import sys, pathlib
from openpyxl import load_workbook
out = pathlib.Path(sys.argv[1])
p = next(out.glob("*测试用例.xlsx"))
wb = load_workbook(p)
wb["测试用例"]["H2"] = None
wb.save(p)
PY
if "$RUN" --verify "$TMP/empty-step-out" >/dev/null 2>&1; then
  echo "[ERROR] 校验未拦截空步骤"
  exit 1
fi
echo "[OK] 空步骤场景已被正确拦截"

echo "== 6. 一致性门禁：缺陷引用/重复编号/模块关联/必填版本 =="
"$REPO_DIR/test-acceptance-docs/.venv/bin/python" - "$REPO_DIR/examples/sample-spec.json" "$TMP" <<'PY'
import copy, json, sys
base = json.load(open(sys.argv[1], encoding="utf-8"))
tmp = sys.argv[2]
def save(name, spec):
    json.dump(spec, open(f"{tmp}/{name}.json", "w", encoding="utf-8"), ensure_ascii=False)
s = copy.deepcopy(base); s["modules"][0]["cases"][1]["defect_ids"] = "#9999"; save("bad-ref", s)
s = copy.deepcopy(base); s["modules"][0]["cases"][0]["id"] = "TC-1"; s["modules"][0]["cases"][1]["id"] = "TC-1"; save("dup-id", s)
s = copy.deepcopy(base); s["defects"][0]["module_id"] = "999"; save("bad-module", s)
s = copy.deepcopy(base); s["project"]["doc_version"] = ""; s["project"]["version"] = ""; save("no-version", s)
s = copy.deepcopy(base); s["modules"][0]["cases"][1]["actual"] = ""; s["modules"][0]["cases"][1]["result"] = "通过"; save("pass-no-actual", s)
PY
for name in bad-ref dup-id bad-module no-version pass-no-actual; do
  if "$RUN" "$TMP/$name.json" --out "$TMP/$name-out" >/dev/null 2>&1; then
    echo "[ERROR] 未拦截 $name"
    exit 1
  fi
done
echo "[OK] 缺陷引用 / 重复编号 / 模块关联 / 缺失版本 / 通过但无实际结果 均被拦截"

echo "== 7. 全部通过 =="
echo "[PASS] smoke tests"
