# TestSkills

测试相关 skill 集合。每个子目录是一个独立 skill，遵循 Claude Code skill 规范（`SKILL.md` + `scripts/` + `references/`）。

## 包含的 skill

| Skill | 说明 |
| --- | --- |
| `test-acceptance-docs` | 一键生成标准化测试验收三件套：测试方案（docx）、测试用例（xlsx）、测试报告（docx），可选缺陷清单 xlsx |

## 快速开始

### 1. 克隆仓库

```bash
git clone https://github.com/JackLiKa/TestSkills.git
cd TestSkills
```

### 2. 安装 skill 到本机

```bash
./install.sh
```

默认会为仓库里的每个 skill 创建软链接到 `~/.claude/skills/<name>`（Claude Code 全局 skills 目录）、`~/.agents/skills/<name>` 和 `${CODEX_HOME:-~/.codex}/skills/<name>`（Codex 全局 skills 目录）。脚本可重复执行；若目标位置已有同名实体目录会先自动备份为 `<name>.bak-<时间戳>`。

也可以手动安装：把 `test-acceptance-docs/` 拷贝或软链到 `~/.claude/skills/` 下即可。

安装后重启 Claude Code / Codex，输入 `/test-acceptance-docs` 或直接说“生成某项目的验收文档”即可触发。

### 3. 直接使用（不装 skill）

```bash
test-acceptance-docs/run.sh --template > spec.json     # 生成规格模板
# 编辑 spec.json 填入模块、用例、缺陷
test-acceptance-docs/run.sh spec.json --out out/       # 生成三件套
test-acceptance-docs/run.sh --verify out/              # 校验一致性（必须 [PASS]）
```

首次运行 `run.sh` 会自动在 skill 目录下创建 `.venv` 并安装 `python-docx`、`openpyxl`（需要 Python 3.10+ 与网络）。

## test-acceptance-docs

将一个项目或部分模块的测试信息（模块、用例、结果、缺陷）生成格式统一的验收文档：

- `<项目名>(<版本>)-测试方案.docx` — 项目信息、环境、策略、方案修改记录、功能测试点
- `<项目名>(<版本>)-测试用例.xlsx` — 用例明细，含测试结论下拉、状态条件格式、筛选、冻结表头
- `<项目名>(<版本>)-测试报告.docx` — 测试概要、用例执行统计、缺陷分析、测试结论、附件
- `<项目名>-缺陷.xlsx` — 有缺陷数据时额外生成

字段说明见 `test-acceptance-docs/references/field-spec.md`，解析已有 docx/xlsx 的方法见 `test-acceptance-docs/references/input-formats.md`。

### 数据质量门禁

生成前和 `--verify` 都会检查，不合格直接报错并列出用例编号/问题，不会静默生成：

- 用例 `name` 不能为空、不能只是路径/URL（如 `/en desktop`），需写“对象+动作+场景”
- 用例 `steps` 不能为空、不能只有 URL/路径、不能用“执行用例名称所述操作”等占位模板
- 用例 `expected` 不能为空、不能用“按页面操作后得到预期行为”等占位话术
- 结论为 `通过`/`不通过` 时 `actual` 必须填写（不再自动用预期结果填充）
- `modules[].name` 不能为空；模块 id、用例编号、缺陷 ID 不得重复；缺陷的 `module_id` 须存在于 `modules[].id`；用例 `defect_ids` 引用的缺陷须存在于 `defects[]`；`project.doc_version` 或 `version` 不能为空

### 示例

```bash
./test-acceptance-docs/run.sh examples/sample-spec.json --out /tmp/demo-out
./test-acceptance-docs/run.sh --verify /tmp/demo-out
```

### 验证

```bash
./tests/smoke.sh
```

会依次执行模板生成、示例生成、校验通过、故意改坏用例表后校验失败、数据质量门禁（空步骤/纯URL步骤/路径名称/占位预期）、手改造成空步骤的拦截、以及缺陷引用/重复编号/模块关联/缺失版本等一致性检查。

## 目录

```
TestSkills/
├── install.sh                    # 安装仓库内 skill 到 ~/.claude/skills
├── test-acceptance-docs/         # 验收三件套 skill
│   ├── SKILL.md
│   ├── run.sh                    # 入口（自动建 venv）
│   ├── scripts/generate_docs.py  # 生成 + 校验
│   └── references/               # 字段说明、输入格式解析
├── examples/sample-spec.json     # 完整示例规格
└── tests/smoke.sh                # 自测脚本
```
