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

### 示例

```bash
./test-acceptance-docs/run.sh examples/sample-spec.json --out /tmp/demo-out
./test-acceptance-docs/run.sh --verify /tmp/demo-out
```

### 验证

```bash
./tests/smoke.sh
```

会依次执行模板生成、示例生成、校验通过、以及故意改坏用例表后校验失败的检查。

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
