# 解析已有验收材料的要点

环境里通常没有 python-docx/openpyxl 的全局安装，可用 Python 标准库 `zipfile` + `xml.etree.ElementTree` 直接解析 Office XML；生成/校验统一走 skill 的 `run.sh`（自带 venv）。

如有 `textutil`（macOS），可快速把 docx 转文本：
```bash
textutil -convert txt -stdout "xxx.docx"
```

## 测试用例 xlsx

表头（第 1 行）常见列：`一级模块 | 二级模块 | 用例名称 | 优先级 | 用例类型 | 前置条件 | 步骤描述 | 预期结果 | 实际结果 | 测试结论 | 备注 | 维护人`，可能还有 `需求链接` 等附加列。

- 行是“合并风格”的：一级模块/二级模块/用例名称等往往只在该组第一行出现，后续行留空——向下填充后再分组
- 一个用例可能占多行（多个预期结果），取该用例第一行的名称、步骤等
- `测试结论` 的取值：通过 / 不通过 / 未测试 / 挂起
- 同一工作簿可能有隐藏的选项 sheet（如“通过/不通过/未测试/挂起”），忽略即可

解析 demo（只读）：
```python
import zipfile
from xml.etree import ElementTree as ET
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
z = zipfile.ZipFile(path)
ss = ET.fromstring(z.read('xl/sharedStrings.xml'))
strings = [''.join(t.text or '' for t in si.iter(NS+'t')) for si in ss.findall(NS+'si')]
root = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
for row in root.iter(NS+'row'):
    for c in row.findall(NS+'c'):
        v = c.find(NS+'v')
        val = strings[int(v.text)] if c.get('t')=='s' and v is not None else (v.text if v is not None else '')
```

## 缺陷 xlsx

表头通常为：`ID | 标题 | 优先级 | 状态 | 负责人 | 创建者 | 创建时间`。
- `创建时间` 可能是 Excel 序列号（如 `46042.689`），转换：`datetime(1899,12,30) + timedelta(days=float(v))`
- 状态映射到报告归类：`关闭/已解决/已关闭/验证通过/完成` → 已解决；`挂起/暂缓/延期` → 挂起；其余（未开始/处理中/待验证…）→ 未解决

## 测试方案 docx

结构：标题 + 信息表（项目名称、测试系统、测试软件版本、环境要求、其他要求、测试背景说明、测试目的、测试策略选择）+ 方案历史修改记录表 + “一、功能测试”表（编号 | 功能点 | 测试重点描述 | 优先级）。

## 测试报告 docx

结构：标题、编写人/日期、目录、1 测试概要（项目信息、测试阶段：测试目的/范围/策略）、2.1 测试用例执行结果统计表（需求 | 编写案例数 | 通过数 | 不通过数 | 未执行数 | 通过率）、2.2 缺陷分析表（需求 | 发现缺陷数 | 已解决 | 未解决 | 挂起 | 解决率）、3 测试结论、4 附件。

从旧报告可以反向提取 `project` 字段（背景、策略、评估语等），但数字类字段一律以用例/缺陷明细重新计算为准。
